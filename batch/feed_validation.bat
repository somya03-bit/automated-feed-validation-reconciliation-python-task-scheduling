@echo off
setlocal
cd /d "%~dp0.."
if not defined PYTHON_EXE set "PYTHON_EXE=python"
echo Starting Oracle vs Rubik feed validation...
"%PYTHON_EXE%" src\Oracle_Daily_feed.py
if errorlevel 1 goto :fail
"%PYTHON_EXE%" src\Rubik_Daily_Feed.py
if errorlevel 1 goto :fail
"%PYTHON_EXE%" src\Final_Feed_Validation.py
if errorlevel 1 goto :fail
"%PYTHON_EXE%" src\Final_Validation_datalake.py
if errorlevel 1 goto :fail
echo Validation completed successfully.
exit /b 0
:fail
echo Validation failed. Check script output.
exit /b 1
