@echo off
setlocal EnableExtensions DisableDelayedExpansion
if not defined NIKAS_1C_REPORT exit /b 1
if not exist "%~dp0OfficeLink_Word_Setup.exe" goto missing
set "wordAction="
if /i "%~1"=="install" goto prepare
if /i not "%~1"=="uninstall" exit /b 1
set "wordAction=/uninstall"

:prepare
if not defined TEMP goto withoutStatus
set "wordStatus=%TEMP%\NikaS-Word-status-%RANDOM%-%RANDOM%-%RANDOM%.txt"
type nul 2>nul >"%wordStatus%"
if errorlevel 1 goto withoutStatus
"%~dp0OfficeLink_Word_Setup.exe" %wordAction% /report "%NIKAS_1C_REPORT%" /status "%wordStatus%"
set "wordCode=%errorlevel%"
if exist "%wordStatus%" type "%wordStatus%"
if exist "%wordStatus%" del /q "%wordStatus%" 2>nul
exit /b %wordCode%

:withoutStatus
"%~dp0OfficeLink_Word_Setup.exe" %wordAction% /report "%NIKAS_1C_REPORT%"
exit /b %errorlevel%

:missing
echo В папке Support\Word отсутствует OfficeLink_Word_Setup.exe. Извлеките весь архив заново.
exit /b 1
