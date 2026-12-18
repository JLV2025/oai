@echo off
title Outlook AI 助手 - 本机服务

cd /d "%~dp0"

where node >nul 2>nul
if errorlevel 1 (
  echo [错误] 未找到 Node.js，请先安装 Node.js 24 及以上版本。
  pause
  exit /b 1
)

if not exist "node_modules\" (
  echo 正在安装依赖（首次运行，可能需要几分钟）...
  call npm install
  if errorlevel 1 (
    echo [错误] 依赖安装失败。
    pause
    exit /b 1
  )
)

if not exist "dist\taskpane.html" (
  echo 正在构建任务窗格页面...
  call npm run build
  if errorlevel 1 (
    echo [错误] 构建失败。
    pause
    exit /b 1
  )
)

if not exist "config\providers.json" (
  if exist "config\providers.example.json" (
    copy "config\providers.example.json" "config\providers.json" >nul
    echo 已根据示例创建 config\providers.json，可在任务窗格「设置」里填写 API Key。
  )
)

echo.
echo 正在启动本机 AI 助手服务：https://localhost:3000/taskpane.html
echo 使用期间请保持本窗口打开；关闭窗口或按 Ctrl+C 即可停止服务。
echo 首次启动若弹出证书确认框，请点「是」允许安装本机 localhost 证书。
echo 在 Outlook 里点功能区「AI 助手」按钮即可打开任务窗格。
echo.

chcp 65001 >nul
call npm start
set "EXIT_CODE=%errorlevel%"
chcp 936 >nul
if not "%EXIT_CODE%"=="0" (
  echo.
  echo [错误] 服务异常退出。若提示端口被占用，说明服务可能已经在运行。
  pause
)
