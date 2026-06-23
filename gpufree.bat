@echo off
chcp 65001 >nul
REM Unload all resident Ollama models to free VRAM (e.g. before gaming).
where py >nul 2>nul && (py "%~dp0gpufree.py") || (python "%~dp0gpufree.py")
