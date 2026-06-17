@echo off
setlocal

python "%~dp0ppt_notes_tool.py" --pause import %*
exit /b %ERRORLEVEL%
