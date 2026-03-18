@echo off
title Avvio Sistema Gestione Ritiri
echo Sto avviando il pannello operativo... attendere.

:: Ci spostiamo FISICAMENTE nella cartella "Sistema" partendo dalla posizione esatta di questo file .bat
cd /d "%~dp0Sistema"

:: Ora che siamo dentro "Sistema", lanciamo Streamlit
py -m streamlit run assistente_ritiri.py

pause