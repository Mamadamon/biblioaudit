@echo off
chcp 1251 >nul 2>&1
setlocal enabledelayedexpansion
title Установка BiblioAudit

echo.
echo  ============================================================
echo    BiblioAudit - аудит цитирования по ГОСТ
echo    Установка надстройки для Microsoft Word
echo  ============================================================
echo.

set "SRC=%~dp0BiblioAudit.dot"
set "DEST=%APPDATA%\Microsoft\Word\STARTUP"

rem ---- 1. Проверка исходного файла ---------------------------------------
if not exist "%SRC%" (
    echo  [ОШИБКА] Не найден файл BiblioAudit.dot
    echo.
    echo  Он должен лежать в той же папке, что и этот установщик:
    echo  %~dp0
    echo.
    goto :fail
)

rem ---- 2. Проверка, что Word закрыт ---------------------------------------
tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
if not errorlevel 1 (
    echo  [ВНИМАНИЕ] Microsoft Word сейчас запущен.
    echo.
    echo  Закройте все окна Word и нажмите любую клавишу для продолжения.
    echo  Для отмены закройте это окно.
    echo.
    pause >nul
    tasklist /FI "IMAGENAME eq WINWORD.EXE" 2>nul | find /I "WINWORD.EXE" >nul
    if not errorlevel 1 (
        echo  [ОШИБКА] Word всё ещё запущен. Установка прервана.
        echo.
        goto :fail
    )
)

rem ---- 3. Создание папки автозагрузки Word ---------------------------------
if not exist "%DEST%" (
    mkdir "%DEST%" 2>nul
    if not exist "%DEST%" (
        echo  [ОШИБКА] Не удалось создать папку:
        echo  %DEST%
        echo.
        goto :fail
    )
)

rem ---- 4. Копирование ------------------------------------------------------
copy /Y "%SRC%" "%DEST%\BiblioAudit.dot" >nul
if errorlevel 1 (
    echo  [ОШИБКА] Не удалось скопировать файл.
    echo  Возможно, он открыт в Word или папка защищена от записи.
    echo.
    goto :fail
)

if not exist "%DEST%\BiblioAudit.dot" (
    echo  [ОШИБКА] Файл не появился в папке назначения.
    echo.
    goto :fail
)

rem ---- 5. Готово -----------------------------------------------------------
echo  [ГОТОВО] Надстройка установлена.
echo.
echo  Расположение:
echo    %DEST%\BiblioAudit.dot
echo.
echo  ------------------------------------------------------------
echo   КАК ПОЛЬЗОВАТЬСЯ
echo  ------------------------------------------------------------
echo.
echo   1. Запустите Microsoft Word.
echo   2. Откройте статью со списком литературы.
echo   3. Word 2007 и новее:  вкладка "Надстройки" -^> кнопка
echo                          "Аудит цитирования".
echo      Word 97 - 2003:     панель инструментов "BiblioAudit".
echo.
echo      Если кнопки нет: нажмите Alt+F8, выберите BiblioAuditRun
echo      и нажмите "Выполнить".
echo.
echo   4. Укажите порог пакетного цитирования (по умолчанию 7).
echo   5. Отчёт "АудитЛит имя_файла.docx" будет сохранён рядом
echo      с вашей статьёй и открыт в новом окне.
echo.
echo  Для удаления запустите "Удалить BiblioAudit.cmd".
echo.
echo  Нажмите любую клавишу для выхода...
pause >nul
endlocal
exit /b 0

:fail
echo  Нажмите любую клавишу для выхода...
pause >nul
endlocal
exit /b 1
