@echo off
rem Use Python 3.11 (bundled with tkinter) in windowed mode.
set "PYW="
for /f "usebackq delims=" %%p in (`py -3.11 -c "import sys; print(sys.executable.replace('python.exe', 'pythonw.exe'))"`) do set "PYW=%%p"
if not defined PYW (
  echo Python 3.11 not found. Please install Python 3.11 with tkinter.
  pause
  exit /b 1
)
for %%f in ("%~dp0*.pyw") do (
  start "" "%PYW%" "%%f"
  exit /b
)
