@echo off
chcp 65001 >nul
cd /d "%~dp0"

echo ===========================================================
echo  Construire COMPLETEAZA_AR.exe
echo ===========================================================
echo.
echo Acest pas se face O SINGURA DATA, pe calculatorul TAU (cel
echo care are deja Python instalat). Rezultatul (fisierul .exe)
echo poate fi apoi copiat pe orice alt calculator Windows, FARA
echo sa mai fie nevoie de Python acolo.
echo.

echo [1/3] Instalez PyInstaller...
pip install pyinstaller pypdf openpyxl reportlab
if errorlevel 1 (
    echo.
    echo EROARE la instalare. Verifica daca "python" si "pip" sunt
    echo instalate si adaugate la PATH, apoi incearca din nou.
    pause
    exit /b 1
)

echo.
echo [2/3] Construiesc executabilul (poate dura 1-2 minute)...
pyinstaller --noconfirm --onefile --windowed --name COMPLETEAZA_AR ^
    --add-data "AR_model.pdf;." ^
    --add-data "Borderou_model.xlsx;." ^
    --collect-all reportlab ^
    interfata.py

if errorlevel 1 (
    echo.
    echo EROARE la construire. Verifica mesajele de mai sus.
    pause
    exit /b 1
)

echo.
echo [3/3] Pregatesc folderul final...
if not exist "COMPLETEAZA_AR_portabil" mkdir "COMPLETEAZA_AR_portabil"
copy /Y "dist\COMPLETEAZA_AR.exe" "COMPLETEAZA_AR_portabil\" >nul
copy /Y "date_AR.xlsx" "COMPLETEAZA_AR_portabil\" >nul

echo.
echo ===========================================================
echo  GATA!
echo ===========================================================
echo.
echo Folderul "COMPLETEAZA_AR_portabil" contine acum:
echo   - COMPLETEAZA_AR.exe
echo   - date_AR.xlsx
echo.
echo Copiaza acest folder (ambele fisiere) pe orice alt calculator
echo Windows si ruleaza COMPLETEAZA_AR.exe direct, cu dublu-click.
echo Nu mai e nevoie de Python, pip sau alte instalari acolo.
echo.
echo Nota: la prima rulare pe alt calculator, Windows Defender/
echo SmartScreen poate afisa un avertisment ("Windows a protejat
echo PC-ul"), fiindca fisierul nu e semnat digital. Se apasa
echo "More info" / "Mai multe informatii" si apoi "Run anyway" /
echo "Executare oricum". E normal pentru programe facute cu
echo PyInstaller, nu inseamna ca fisierul ar fi periculos.
echo.
pause
