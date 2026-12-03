@echo off
rem MdC Studio: doble clic para abrir. La primera vez instala lo necesario (requiere Python 3.10+).
cd /d "%~dp0"
set PY=python
where python >NUL 2>NUL || set PY=py
%PY% --version >NUL 2>NUL || (
  echo No se encontro Python. Instalelo desde https://www.python.org/downloads/ marcando "Add python.exe to PATH" y vuelva a abrir este archivo.
  pause
  exit /b 1
)
%PY% -c "import fastapi, uvicorn, openpyxl, lxml, multipart" 2>NUL || %PY% -m pip install -r requirements.txt
%PY% iniciar.py %*
pause
