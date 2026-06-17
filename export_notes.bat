@echo off
setlocal

python "%~dp0ppt_notes_tool.py" --pause export %*
exit /b %ERRORLEVEL%
