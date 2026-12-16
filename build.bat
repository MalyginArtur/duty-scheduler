@echo off
rem Запускать на Windows!
pyinstaller --onefile --windowed --name DutyScheduler app.py
echo Готово: %cd%\dist\DutyScheduler.exe
pause
