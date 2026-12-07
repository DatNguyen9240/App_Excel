@echo off
chcp 65001 >nul
cd /d "%~dp0"
title PDF to Excel Studio
echo ============================================
echo   PDF to Excel Studio - Dang khoi dong...
echo   Mo trinh duyet tai: http://127.0.0.1:8765
echo   Bam Ctrl+C de dung chuong trinh.
echo ============================================
python app.py --open
pause
