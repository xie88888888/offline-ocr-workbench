@echo off
chcp 65001 >nul
echo ====================================================
echo   正在安装本地离线 OCR 所需依赖（仅首次需要联网）
echo ====================================================
python --version >nul 2>&1
if errorlevel 1 (
    echo [错误] 未检测到 Python，请先安装 Python 3.9~3.12（安装时勾选 Add Python to PATH）
    pause
    exit /b 1
)
if not exist venv (
    echo 正在创建独立虚拟环境 venv ...
    python -m venv venv
)
echo 正在通过清华镜像加速安装依赖包 ...
venv\Scripts\python.exe -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple -r requirements.txt
echo.
echo ====================================================
echo   安装完成！以后断网也能用，直接双击「一键启动.bat」即可
echo ====================================================
pause
