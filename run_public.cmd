@echo off
rem 공개 주소용: 이 노트북을 서버로 쓴다. Tailscale Funnel이 8000번을 https 주소로 내보낸다
cd /d "%~dp0"
set DATA_DIR=%~dp0data_public
set PUBLIC=1
..\starter\.venv\Scripts\python -X utf8 -m uvicorn app:app --host 127.0.0.1 --port 8000
pause
