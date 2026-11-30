#!/bin/bash
# 双击启动智慧零售交付月报看板（本地服务模式，后台保存实时同步）
cd "$(dirname "$0")"
echo "正在启动看板服务..."
python3 server.py
