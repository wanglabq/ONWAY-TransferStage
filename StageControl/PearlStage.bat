@echo off
REM Transfer Pearl stage controller (X/Y/Z/R). See INSTALL.md.
cd /d "%~dp0"
if exist ".venv\Scripts\pythonw.exe" (
  start "" ".venv\Scripts\pythonw.exe" PearlStage.py
) else (
  py -3 PearlStage.py
  pause
)
