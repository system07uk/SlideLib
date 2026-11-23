@echo off
rem SlideLib 화면을 띄운다 (명령 창 없이)
rem Python 을 찾는 차례: 이 폴더의 .venv → C:\PY_venvs\PPT_Slide_Lib (가상 환경) → PATH 의 pythonw
set "PY=%~dp0.venv\Scripts\pythonw.exe"
if not exist "%PY%" set "PY=C:\PY_venvs\PPT_Slide_Lib\Scripts\pythonw.exe"
if not exist "%PY%" set "PY=pythonw"
start "" "%PY%" "%~dp0slidelib_app.py"
