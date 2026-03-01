#!/bin/bash
cd "$(dirname "$0")"

# 自动创建虚拟环境并安装依赖（首次运行时）
if [ ! -d ".venv" ]; then
    echo "首次运行，正在配置环境..."
    /opt/homebrew/bin/python3 -m venv .venv
    .venv/bin/pip install -q yfinance openpyxl
    echo "配置完成！"
fi

.venv/bin/python3 report_manager.py

# Close the Terminal window after the app exits
osascript -e 'tell application "Terminal" to close front window' &>/dev/null &
