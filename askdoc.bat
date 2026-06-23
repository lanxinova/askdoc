@echo off
chcp 65001 >nul
REM askdoc CLI launcher. Usage: askdoc "file" [-p "question"] [--pages 50-60] [-digest] [--model name]
where py >nul 2>nul && (py "%~dp0ask_doc.py" %*) || (python "%~dp0ask_doc.py" %*)
