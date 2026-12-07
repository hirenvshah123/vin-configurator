@echo off
REM VIN Configurator - installs the Excel add-in for this Windows user only (no admin rights needed).
REM 1) downloads manifest.xml from GitHub Pages  2) registers it with Excel (Office developer sideload key)
set DIR=%USERPROFILE%\VINConfigurator
tasklist /FI "IMAGENAME eq EXCEL.EXE" | find /I "EXCEL.EXE" >nul && (echo Please close ALL Excel windows first, then run this again. & pause & exit /b 1)
REM clear Excel's saved copy of web add-ins so the newest version loads
if exist "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef" rd /s /q "%LOCALAPPDATA%\Microsoft\Office\16.0\Wef"
if not exist "%DIR%" mkdir "%DIR%"
curl -s -L -o "%DIR%\manifest.xml" https://hirenvshah123.github.io/vin-configurator/manifest.xml
if not exist "%DIR%\manifest.xml" (echo Download failed - check internet access. & pause & exit /b 1)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "VINConfigurator" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul
echo.
echo VIN Configurator installed. Close ALL Excel windows, then reopen VIN_Bundle_Configurator.xlsx.
echo Look for the "VIN Configurator" button on the Home tab (far right).
echo To uninstall: reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v VINConfigurator /f
echo.
pause
