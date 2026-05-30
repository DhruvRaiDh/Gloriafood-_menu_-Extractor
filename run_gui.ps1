$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot
& "C:\Users\Username\AppData\Local\Programs\Python\Python312\python.exe" .\foodbooking_gui.py --port 8765 --open
