@echo off
chcp 1251 >nul 2>&1
setlocal
title Удаление BiblioAudit

echo.
echo  ============================================================
echo    BiblioAudit - удаление надстройки
echo  ============================================================
echo.

set "DEST=%APPDATA%\Microsoft\Word\STARTUP\BiblioAudit.dot"

if not exist "%DEST%" (
    echo  Надстройка не установлена - удалять нечего.
    echo.
    goto :done
)

tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
    echo  [ВНИМАНИЕ] Microsoft Word сейчас запущен.
    echo.
    echo  Закройте все окна Word и нажмите любую клавишу.
    echo.
    pause >nul
    tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
    if not errorlevel 1 (
        echo  [ОШИБКА] Word всё ещё запущен. Удаление прервано.
        echo.
        goto :done
    )
)

del /F /Q "%DEST%" 2>nul

if exist "%DEST%" (
    echo  [ОШИБКА] Не удалось удалить файл:
    echo  %DEST%
) else (
    echo  [ГОТОВО] Надстройка удалена.
    echo.
    echo  Ваши документы и сохранённые отчёты не затронуты.
)

:done
echo.
echo  Нажмите любую клавишу для выхода...
pause >nul
endlocal
exit /b 0
