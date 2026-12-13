@echo off
chcp 65001 >nul
title Academic PPT Studio v1.2.0 - 一键安装向导
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install.ps1"
pause
