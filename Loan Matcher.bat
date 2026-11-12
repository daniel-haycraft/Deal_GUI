@echo off
cd /d "%~dp0"
rem First run: installs anything missing, then opens the app with no console window
python -c "import customtkinter, tkinterdnd2, pandas, openpyxl, requests" 2>nul || python -m pip install customtkinter tkinterdnd2 pandas openpyxl requests
start "" pythonw "loan_matcher.py"
