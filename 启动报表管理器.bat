@echo off
chcp 65001 >nul
cd /d "%~dp0"

REM Auto-create venv and install dependencies on first run
if not exist ".venv" (
    echo 首次运行，正在配置环境...
    python -m venv .venv
    .venv\Scripts\pip install -q yfinance openpyxl
    echo 配置完成！
)

.venv\Scripts\python report_manager.py
