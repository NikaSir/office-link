@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
set "action="
if /i "%~1"=="install" set "action=install"
if /i "%~1"=="uninstall" set "action=remove"
if not defined action goto invalidAction

if not exist "%~dp0OfficeLink_Outlook_Setup.exe" goto noFiles
echo Outlook — проверка и выполнение выбранного действия.
"%~dp0OfficeLink_Outlook_Setup.exe" "%action%"
exit /b %errorlevel%

:noFiles
echo В комплекте отсутствует установщик Outlook. Извлеките архив целиком и повторите запуск.
exit /b 1
:invalidAction
echo Неизвестная команда установщика Outlook. Используйте install или uninstall.
exit /b 1
