@echo off
cd /d "%~dp0streamlit"
python -m pip show streamlit >nul 2>&1 || python -m pip install -r requirements.txt
python -m streamlit run app.py
