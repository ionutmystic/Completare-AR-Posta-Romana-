@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Rulez completarea formularelor AR...
echo.
python completeaza_AR.py
if errorlevel 1 (
    echo.
    echo A aparut o eroare mai sus. Verifica mesajul si incearca din nou.
)
echo.
echo ==========================================
echo Apasa orice tasta pentru a inchide fereastra.
pause >nul
