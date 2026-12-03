@echo off
chcp 65001 >nul
cd /d "%~dp0"
where py >nul 2>&1
if errorlevel 1 (
 echo Python bulunamadi. python.org adresinden Python 3 kurun.
 pause
 exit /b 1
)
py -3 -c "import fitz; import mini_excel" >nul 2>&1
if errorlevel 1 (
 echo Gerekli kutuphaneler kuruluyor. Ilk kurulum icin internet gerekli.
 py -3 -m pip install pymupdf
 if errorlevel 1 (
  echo Kurulum yapilamadi. Python ve baglanti durumunu kontrol edin.
  pause
  exit /b 1
 )
)
py -3 sigorta_referans_v4.py
if errorlevel 1 pause
