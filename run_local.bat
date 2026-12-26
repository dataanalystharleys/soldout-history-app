@echo off
title Sold Out History
cd /d "%~dp0"
python -m streamlit run streamlit_app.py
pause
