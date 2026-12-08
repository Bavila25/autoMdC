@echo off
rem MdC Studio: doble clic para abrir. La primera vez crea un entorno propio (.venv) e instala lo necesario.
rem Usa Python 3.13 a 3.10 si estan (las versiones mas nuevas aun no traen lxml listo para instalar).
cd /d "%~dp0"
set VPY=.venv\Scripts\python.exe
if exist "%VPY%" goto deps

set PY=
for %%V in (3.13 3.12 3.11 3.10) do (
  if not defined PY (
    py -%%V --version >NUL 2>NUL && set PY=py -%%V
  )
)
if not defined PY (
  python --version >NUL 2>NUL && set PY=python
)
if not defined PY (
  echo No se encontro Python. Instalelo desde https://www.python.org/downloads/ ^(3.12 recomendado^) marcando "Add python.exe to PATH" y vuelva a abrir este archivo.
  pause
  exit /b 1
)
echo Creando el entorno de MdC Studio con %PY% ...
%PY% -m venv .venv || (
  echo No se pudo crear el entorno .venv.
  pause
  exit /b 1
)

:deps
"%VPY%" -c "import fastapi, uvicorn, openpyxl, lxml, multipart" 2>NUL || (
  echo Instalando dependencias ^(solo la primera vez^)...
  "%VPY%" -m pip install --disable-pip-version-check -q -r requirements.txt || (
    echo No se pudieron instalar las dependencias. Si su Python es 3.14 o mas nuevo, instale Python 3.12, borre la carpeta .venv y vuelva a abrir este archivo.
    pause
    exit /b 1
  )
)
"%VPY%" iniciar.py %*
pause
