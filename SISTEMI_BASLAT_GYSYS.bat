@echo off
title GYSYS - Gida ve Yem Subesi Yonetim Sistemi
cd /d "%~dp0"
echo ============================================================
echo   GYSYS - Gida ve Yem Subesi Yonetim Sistemi Baslatiliyor
echo   (5996 Sayili Kanun IPC, Mevzuat ve El Kitabi Platformu)
echo ============================================================
start "" http://localhost:5173
npm run dev
pause
