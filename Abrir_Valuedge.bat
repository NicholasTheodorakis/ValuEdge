@echo off
title Valuedge
cd /d "%~dp0"
set "PATH=%PATH%;%LOCALAPPDATA%\Microsoft\WinGet\Links;%LOCALAPPDATA%\Microsoft\WinGet\Packages\astral-sh.uv_Microsoft.Winget.Source_8wekyb3d8bbwe"
echo Abrindo o Valuedge no navegador. Deixe esta janela aberta enquanto usa.
echo Para encerrar, feche esta janela.
uv run streamlit run app.py
pause
