#!/bin/bash
# 番茄扫版 · macOS / Linux 每日运行入口（供 launchd / cron 调用）
cd "$(dirname "$0")/.." || exit 1
mkdir -p logs
export TZ=Asia/Shanghai
PY="$(command -v python3 || command -v python)"
"$PY" scripts/fanqie_scan.py --data-dir data --reports-dir reports --depth 30 >> logs/daily.log 2>&1
