@echo off
chcp 65001 >nul
REM 番茄扫版 · Windows 每日运行入口（供“任务计划程序”调用）
cd /d "%~dp0\.."
if not exist logs mkdir logs
set TZ=Asia/Shanghai
python scripts\fanqie_scan.py --data-dir data --reports-dir reports --depth 30 >> logs\daily.log 2>&1
