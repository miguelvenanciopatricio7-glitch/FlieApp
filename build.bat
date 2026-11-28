@echo off
REM Gera o executavel portatil dist\FileApp.exe (precisa do Python 3.10+ instalado).
cd /d "%~dp0"
python -m venv .venv || goto :erro
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt || goto :erro
pyinstaller --noconfirm --clean --onefile --windowed --name FileApp ^
  --collect-submodules reportlab --hidden-import win32com.client --hidden-import pythoncom ^
  FileApp.py || goto :erro
echo.
echo Pronto! O executavel esta em: %~dp0dist\FileApp.exe
pause
exit /b 0
:erro
echo Ocorreu um erro durante a geracao do executavel.
pause
exit /b 1
