@echo off
chcp 65001 >nul
echo ========================================
echo   生产操作助手 - 打包工具
echo ========================================
echo.
echo [1/3] 安装依赖...
pip install -r requirements.txt
echo.
echo [2/3] 安装 Playwright 浏览器...
playwright install chromium
echo.
echo [3/3] 打包成 EXE...
pyinstaller --onefile --windowed --name "生产操作助手" --add-data "config.json;." main.py
echo.
echo ========================================
echo   打包完成！
echo   EXE 文件在 dist\生产操作助手.exe
echo ========================================
pause
