@echo off
setlocal
set "WORD_SUPPORT_BUILD_PYTHON=%~dp0..\.venv\Scripts\python.exe"
if exist "%WORD_SUPPORT_BUILD_PYTHON%" (
    "%WORD_SUPPORT_BUILD_PYTHON%" -B -X utf8 "%~dp0build_portable.py" %*
) else (
    py -3.15 -B -X utf8 "%~dp0build_portable.py" %*
)
exit /b %ERRORLEVEL%
