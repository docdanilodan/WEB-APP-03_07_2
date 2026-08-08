@echo off
cd /d "%~dp0"
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
streamlit run WEB_APP_03_07.py
pause
