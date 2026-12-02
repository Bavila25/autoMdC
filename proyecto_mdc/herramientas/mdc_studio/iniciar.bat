@echo off
cd /d "%~dp0"
python -c "import fastapi, uvicorn, openpyxl, lxml" 2>NUL || python -m pip install -r requirements.txt
python iniciar.py %*
pause
