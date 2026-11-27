@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv (
    echo [1/3] Создаю виртуальное окружение .venv ...
    python -m venv .venv || (echo Python не найден. Установите с python.org и отметьте "Add python.exe to PATH" & pause & exit /b 1)
)
call .venv\Scripts\activate.bat
echo [2/3] Устанавливаю пакеты ...
python -m pip install --quiet --upgrade pip
python -m pip install --quiet -r requirements.txt
echo [3/3] Запускаю сайт: откроется http://localhost:8501
python -m streamlit run app.py
pause
