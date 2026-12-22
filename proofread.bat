@echo off
chcp 65001 >nul
if "%~1"=="" (echo Drag a .docx file onto this icon & pause & exit /b)
py --version || (echo PYTHON IS NOT INSTALLED & pause & exit /b)
py -c "import docx" 2>nul && goto run
echo The library python-docx is missing. Installing downloads it from the internet.
set "ANS="
set /p ANS=Install it now? [y/N] 
if /i not "%ANS%"=="y" (echo Nothing was installed. & pause & exit /b)
py -m pip install python-docx
:run
py "%~dp0proofread.py" "%~1"
echo.
pause
