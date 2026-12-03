@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Python ve gerekli kutuphaneler kuruluyor...
py -3 -m pip install -r requirements.txt
if errorlevel 1 (
 echo KURULUM HATASI: Python 3.10+ kurulumu ve py komutunu kontrol edin.
 pause
 exit /b 1
)
echo Kurulum tamamlandi. Artik 2_CALISTIR.bat dosyasini acabilirsiniz.
pause
