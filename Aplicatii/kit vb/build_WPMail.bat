@echo off
REM Compileaza WPMail.vb cu vbc.exe inclus in Windows (nu necesita Visual Studio)
cd /d "%~dp0"
set VBC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\vbc.exe
if not exist "%VBC%" (
    echo EROARE: nu gasesc %VBC%
    pause
    exit /b 1
)
if not exist "WPMail.vb" (
    echo EROARE: WPMail.vb nu se afla in acelasi folder cu build_WPMail.bat
    pause
    exit /b 1
)
if exist WPMail.exe del WPMail.exe
"%VBC%" /nologo /target:winexe /optimize+ /out:WPMail.exe /win32icon:mail.ico /reference:System.dll,System.Drawing.dll,System.Windows.Forms.dll WPMail.vb
if exist WPMail.exe (
    echo.
    echo Gata: %~dp0WPMail.exe
) else (
    echo.
    echo EROARE: executabilul nu a fost creat. Vezi mesajele de mai sus.
)
pause
