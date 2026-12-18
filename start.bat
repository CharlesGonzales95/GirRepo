@echo off
setlocal
cd /d "%~dp0"
chcp 65001 >nul

rem ---------- Поиск Python 3.13 / 3.12 / 3.11 ----------
set "PYEXE="

for /f "tokens=*" %%i in ('py -3.13 -c "import sys;print(sys.executable)" 2^>nul') do set "PYEXE=%%i"
if not defined PYEXE for /f "tokens=*" %%i in ('py -3.12 -c "import sys;print(sys.executable)" 2^>nul') do set "PYEXE=%%i"
if not defined PYEXE for /f "tokens=*" %%i in ('py -3 -c "import sys;print(sys.executable)" 2^>nul') do set "PYEXE=%%i"
if not defined PYEXE for /f "tokens=*" %%i in ('python -c "import sys;print(sys.executable)" 2^>nul') do set "PYEXE=%%i"

rem Прямые пути — на случай, когда PATH ещё не обновился после установки
if not defined PYEXE if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" set "PYEXE=%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
if not defined PYEXE if exist "%ProgramFiles%\Python313\python.exe" set "PYEXE=%ProgramFiles%\Python313\python.exe"
if not defined PYEXE if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PYEXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not defined PYEXE if exist "%ProgramFiles%\Python312\python.exe" set "PYEXE=%ProgramFiles%\Python312\python.exe"

if not defined PYEXE (
    echo [ОШИБКА] Python не найден.
    echo Запустите установщик ЭлектрикСмета ещё раз — он поставит Python автоматически.
    pause
    exit /b 1
)

rem ---------- Проверка и докачка библиотек ----------
"%PYEXE%" -c "import streamlit, pandas, openpyxl" 2>nul
if errorlevel 1 (
    echo Устанавливаю недостающие библиотеки...
    "%PYEXE%" -m pip install --upgrade pip >nul 2>&1
    "%PYEXE%" -m pip install -r requirements.txt
)

rem ---------- Запуск приложения ----------
echo Запускаю ЭлектрикСмета...
start "" cmd /c "timeout /t 3 /nobreak >nul & start "" http://localhost:8501"
"%PYEXE%" -m streamlit run app.py --browser.gatherUsageStats=false --server.headless=true
