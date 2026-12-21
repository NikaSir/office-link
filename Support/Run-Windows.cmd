@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "target=%~1"
set "action=%~2"
set "operation=Установка"
if /i "%action%"=="uninstall" set "operation=Удаление"
if /i not "%target%"=="menu" goto begin

echo Ссылки 1С для Microsoft Office x64. Комплект 1.4.3.
echo Сохраните документы и черновики. Закройте выбранные приложения.
echo(
echo   1. Word
echo   2. Классический Outlook
echo   3. Word и классический Outlook
echo   0. Выход
echo(
choice /c 1230 /n /m "Выберите номер: "
if errorlevel 5 goto menuError
if errorlevel 4 exit /b 0
if errorlevel 3 goto both
if errorlevel 2 goto outlook
if errorlevel 1 goto word
exit /b 0
:both
set "target=both"
goto begin
:outlook
set "target=outlook"
goto begin
:word
set "target=word"

:begin
set "fileName=Office-1C-result-%RANDOM%-%RANDOM%-%RANDOM%.txt"
set "NIKAS_1C_REPORT=%CD%\%fileName%"
call :header 2>nul >"%NIKAS_1C_REPORT%"
if not errorlevel 1 goto ready
if not defined TEMP goto noReport
set "NIKAS_1C_REPORT=%TEMP%\%fileName%"
call :header 2>nul >"%NIKAS_1C_REPORT%"
if errorlevel 1 goto noReport
:ready
set "result=0"
set "reportIncomplete="
set "wordResult="
set "outlookResult="
if /i "%target%"=="outlook" goto runOutlook
echo %operation% для Word...
set "section=Word"
set "worker=runWord"
call :runWorker
set "code=%errorlevel%"
call :status
set "wordResult=%status%"
if /i not "%target%"=="both" goto show
:runOutlook
echo %operation% для классического Outlook...
set "section=Классический Outlook"
set "worker=runOutlookWorker"
call :runWorker
set "code=%errorlevel%"
call :status
set "outlookResult=%status%"

:show
type "%NIKAS_1C_REPORT%" 2>nul || set "reportIncomplete=1"
call :summary
call :summary 2>nul >>"%NIKAS_1C_REPORT%" || set "reportIncomplete=1"
if defined reportIncomplete echo Часть вывода могла не попасть в общий отчёт.
echo(
echo Файл отчёта запуска — "%NIKAS_1C_REPORT%"
goto waitForKey

:summary
echo(
echo ИТОГ
if defined wordResult echo Word — %wordResult%
if defined outlookResult echo Outlook — %outlookResult%
exit /b 0

:runWorker
2>nul >>"%NIKAS_1C_REPORT%" echo(
2>nul >>"%NIKAS_1C_REPORT%" echo --- %section% ---
if not defined TEMP goto localWorkerLog
set "workerLog=%TEMP%\%fileName%.%worker%.console"
type nul 2>nul >"%workerLog%"
if not errorlevel 1 goto captureWorker
:localWorkerLog
set "workerLog=%NIKAS_1C_REPORT%.%worker%.console"
type nul 2>nul >"%workerLog%"
if errorlevel 1 goto directWorker
:captureWorker
call :%worker% >"%workerLog%" 2>&1
set "workerCode=%errorlevel%"
type "%workerLog%" 2>nul >>"%NIKAS_1C_REPORT%" || call :showWorkerLog
del /q "%workerLog%" 2>nul
exit /b %workerCode%
:showWorkerLog
set "reportIncomplete=1"
type "%workerLog%" 2>nul
exit /b 0
:directWorker
set "reportIncomplete=1"
call :%worker%
exit /b %errorlevel%

:header
echo Ссылки 1С для Microsoft Office x64. Комплект 1.4.3.
echo %operation%. %DATE% %TIME%
exit /b 0

:runWord
if not exist "Support\Word\Run-Word.cmd" goto missingWord
call Support\Word\Run-Word.cmd %action%
exit /b %errorlevel%
:missingWord
echo Отсутствует компонент Word. Извлеките архив целиком.
exit /b 1

:runOutlookWorker
if not exist "Support\Outlook\Run-Outlook.cmd" goto missingOutlook
call Support\Outlook\Run-Outlook.cmd %action%
exit /b %errorlevel%
:missingOutlook
echo Отсутствует компонент Outlook. Извлеките архив целиком.
exit /b 1

:status
if "%code%"=="0" goto success
if "%code%"=="2" goto cancelled
if "%code%"=="3" goto warnings
set "result=1"
set "status=ошибка, код %code%. Подробности выше."
exit /b 0
:warnings
if not "%result%"=="1" set "result=3"
set "status=выполнено с замечаниями. Подробности выше."
exit /b 0
:cancelled
if "%result%"=="0" set "result=2"
set "status=отменено пользователем."
exit /b 0
:success
set "status=надстройка зарегистрирована."
if /i "%action%"=="uninstall" set "status=удаление завершено."
exit /b 0

:noReport
echo Не удалось создать отчёт в папке установки и во временной папке Windows.
set "result=1"
goto waitForKey
:menuError
echo Не удалось прочитать выбор. Используйте отдельный файл установки Word или Outlook.
set "result=1"
:waitForKey
echo Нажмите любую клавишу для закрытия окна.
pause >nul
exit /b %result%
