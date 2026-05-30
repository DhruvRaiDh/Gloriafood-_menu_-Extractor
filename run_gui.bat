@echo off
setlocal
cd /d "%~dp0"
"C:\Users\userName\AppData\Local\Programs\Python\Python312\python.exe" foodbooking_gui.py --port 8765 --open
endlocal
