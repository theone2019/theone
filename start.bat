@echo off
chcp 65001 >nul
title 尺寸标注快捷输入
echo 正在启动尺寸标注快捷输入工具...
start "" powershell -NoProfile -ExecutionPolicy Bypass -File "E:\AI\软件\尺寸标注工具.ps1"
