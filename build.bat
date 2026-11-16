@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Сборка markitdown.exe, подождите...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --onefile --noconsole --name markitdown --hidden-import markitdown app.py > build.log 2>&1
echo Код завершения: %errorlevel% >> build.log
echo Готово, см. build.log
timeout /t 5 >nul
