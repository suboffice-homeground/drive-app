@echo off
cd /d "%~dp0"
set PY=python
if exist "..\starter\.venv\Scripts\python.exe" set PY=..\starter\.venv\Scripts\python
if exist ".venv\Scripts\python.exe" set PY=.venv\Scripts\python
start "" http://127.0.0.1:8200
%PY% -m uvicorn app:app --port 8200
pause
