@echo off

cd  ./src

echo Running win.py...
python win.py
if errorlevel 1 (
    echo Error running win.py.
    exit /b 1
)
