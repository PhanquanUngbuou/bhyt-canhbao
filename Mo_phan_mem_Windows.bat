@echo off
REM Bam dup de mo phan mem tren may Windows. Lan dau se tu cai thu vien (can mang).
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Lan dau chay: dang cai dat...
  py -3 -m venv .venv || python -m venv .venv
  ".venv\Scripts\pip" install -q -r requirements.txt
)
".venv\Scripts\python.exe" chay.py
pause
