@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
pushd "%~dp0.." 2>nul
if errorlevel 1 goto unavailable
if not exist "Support\Run-Windows.cmd" goto incomplete
call Support\Run-Windows.cmd outlook uninstall
set "nikasExit=%errorlevel%"
popd
exit /b %nikasExit%
:incomplete
popd
:unavailable
echo Не удалось открыть файлы установки. Извлеките архив целиком и повторите запуск.
echo Нажмите любую клавишу для закрытия окна.
pause >nul
exit /b 1
