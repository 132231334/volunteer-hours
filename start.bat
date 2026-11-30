@echo off
cd /d "%~dp0"
if not exist dist\index.html (
  echo 正在生成网页...
  call npm run build
  if errorlevel 1 exit /b 1
)
cd dist
echo.
echo 本机打开 http://127.0.0.1:8080
echo 同一局域网的同事打开 http://这台电脑的IP:8080
echo 关闭这个窗口就会停止网页。
echo.
python -m http.server 8080
