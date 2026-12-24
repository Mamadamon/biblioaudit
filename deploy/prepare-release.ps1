# =============================================================================
#  BiblioAudit — сборка дистрибутива Office.js-версии
# -----------------------------------------------------------------------------
#  Готовит две вещи:
#    dist\site\        — статика для публикации (GitHub Pages / любой HTTPS-хост)
#    dist\installer\   — папка пользователя: манифест + Установить/Удалить .cmd
#
#  Пример:
#    .\deploy\prepare-release.ps1 -BaseUrl "https://ivanov.github.io/biblioaudit"
# =============================================================================

param(
    [Parameter(Mandatory = $true)]
    [string] $BaseUrl,

    [string] $OutDir = ""
)

$ErrorActionPreference = "Stop"

$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if (-not $OutDir) { $OutDir = Join-Path $root "dist" }

$BaseUrl = $BaseUrl.TrimEnd("/")
if ($BaseUrl -notmatch "^https://") {
    throw "Адрес должен начинаться с https:// — Word отказывается загружать надстройки по http."
}

$siteDir      = Join-Path $OutDir "site"
$installerDir = Join-Path $OutDir "installer"

Write-Host "Базовый адрес : $BaseUrl"
Write-Host "Каталог сборки: $OutDir"
Write-Host ""

# --- 1. Чистая папка сборки ---------------------------------------------------
if (Test-Path $OutDir) { Remove-Item $OutDir -Recurse -Force }
New-Item -ItemType Directory -Force -Path $siteDir, $installerDir | Out-Null

# --- 2. Статика ---------------------------------------------------------------
New-Item -ItemType Directory -Force -Path (Join-Path $siteDir "src\taskpane") | Out-Null
Copy-Item (Join-Path $root "src\taskpane\*") (Join-Path $siteDir "src\taskpane") -Force
Copy-Item (Join-Path $root "assets") $siteDir -Recurse -Force

# GitHub Pages по умолчанию прогоняет содержимое через Jekyll и выбрасывает
# папки, начинающиеся с подчёркивания. Файл .nojekyll это отключает.
Set-Content -Path (Join-Path $siteDir ".nojekyll") -Value "" -Encoding ascii

$siteFiles = Get-ChildItem $siteDir -Recurse -File
Write-Host "Статика: $($siteFiles.Count) файлов, $([math]::Round(($siteFiles | Measure-Object Length -Sum).Sum / 1KB, 1)) КБ"

# --- 3. Манифест с подставленным адресом --------------------------------------
$manifestPath = Join-Path $root "manifest.xml"
$manifest = [System.IO.File]::ReadAllText($manifestPath, [System.Text.Encoding]::UTF8)

$replaced = ([regex]"https://localhost:3000").Matches($manifest).Count
$manifest = $manifest -replace "https://localhost:3000", $BaseUrl

if ($replaced -eq 0) { throw "В манифесте не найдено ни одного адреса https://localhost:3000." }
Write-Host "Манифест: заменено адресов — $replaced"

$guid = ([regex]"<Id>([^<]+)</Id>").Match($manifest).Groups[1].Value.Trim()
if (-not $guid) { throw "Не удалось прочитать <Id> из манифеста." }
Write-Host "GUID надстройки: $guid"

$outManifest = Join-Path $installerDir "manifest.xml"
[System.IO.File]::WriteAllText($outManifest, $manifest, (New-Object System.Text.UTF8Encoding($false)))

# --- 4. Установщик ------------------------------------------------------------
$install = @"
@echo off
chcp 1251 >nul 2>&1
setlocal
title Установка BiblioAudit

echo.
echo  ============================================================
echo    BiblioAudit - аудит цитирования по ГОСТ
echo    Установка панели для Microsoft Word 2016 / 2019 / 2021 / 365
echo  ============================================================
echo.

set "GUID=$guid"
set "SRC=%~dp0manifest.xml"
set "DEST=%LOCALAPPDATA%\BiblioAudit"

if not exist "%SRC%" (
    echo  [ОШИБКА] Рядом с установщиком нет файла manifest.xml
    echo.
    goto :fail
)

rem ---- Проверка версии Office ------------------------------------------------
reg query "HKCU\Software\Microsoft\Office\16.0\Word" >nul 2>&1
if errorlevel 1 (
    echo  [ОШИБКА] Не найден Microsoft Word 2016 или новее.
    echo.
    echo  Для Word 2013 и более ранних версий используйте
    echo  вариант BiblioAudit.dot - он работает начиная с Word 97.
    echo.
    goto :fail
)

rem ---- Копирование манифеста -------------------------------------------------
if not exist "%DEST%" mkdir "%DEST%" 2>nul
copy /Y "%SRC%" "%DEST%\manifest.xml" >nul
if errorlevel 1 (
    echo  [ОШИБКА] Не удалось скопировать манифест в %DEST%
    echo.
    goto :fail
)

rem ---- Регистрация надстройки ------------------------------------------------
reg add "HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer" /v "%GUID%" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul
if errorlevel 1 (
    echo  [ОШИБКА] Не удалось записать параметр реестра.
    echo.
    goto :fail
)

echo  [ГОТОВО] Надстройка установлена.
echo.
echo  ------------------------------------------------------------
echo   КАК ПОЛЬЗОВАТЬСЯ
echo  ------------------------------------------------------------
echo.
echo   1. Запустите Microsoft Word (если он был открыт - перезапустите).
echo   2. Вкладка "Главная" -^> кнопка "BiblioAudit".
echo      Либо: Вставка -^> Надстройки -^> Мои надстройки -^>
echo      вкладка "Общая папка".
echo   3. Нажмите "Провести аудит".
echo.
echo  Панель загружается из интернета:
echo    $BaseUrl
echo  Подключение к сети обязательно.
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
"@

$uninstall = @"
@echo off
chcp 1251 >nul 2>&1
setlocal
title Удаление BiblioAudit

echo.
echo  ============================================================
echo    BiblioAudit - удаление панели
echo  ============================================================
echo.

set "GUID=$guid"
set "DEST=%LOCALAPPDATA%\BiblioAudit"

reg delete "HKCU\SOFTWARE\Microsoft\Office\16.0\Wef\Developer" /v "%GUID%" /f >nul 2>&1
if exist "%DEST%\manifest.xml" del /F /Q "%DEST%\manifest.xml" >nul 2>&1
if exist "%DEST%" rd "%DEST%" >nul 2>&1

echo  [ГОТОВО] Надстройка удалена.
echo.
echo  Перезапустите Word, чтобы панель исчезла из списка.
echo  Ваши документы и сохранённые отчёты не затронуты.
echo.
echo  Нажмите любую клавишу для выхода...
pause >nul
endlocal
exit /b 0
"@

# cmd.exe требует переводов строк CRLF. При LF он читает файл по неверным
# смещениям и съедает первый символ каждой команды: setlocal -> etlocal.
# Here-string наследует переводы строк самого скрипта, поэтому нормализуем явно.
function ConvertTo-Crlf([string] $Text) {
    return ($Text -replace "`r`n", "`n") -replace "`n", "`r`n"
}

$cp1251 = [System.Text.Encoding]::GetEncoding(1251)
[System.IO.File]::WriteAllText((Join-Path $installerDir "Установить BiblioAudit.cmd"), (ConvertTo-Crlf $install), $cp1251)
[System.IO.File]::WriteAllText((Join-Path $installerDir "Удалить BiblioAudit.cmd"), (ConvertTo-Crlf $uninstall), $cp1251)

# Контроль: батник с LF неработоспособен, лучше упасть на сборке.
foreach ($cmdFile in @("Установить BiblioAudit.cmd", "Удалить BiblioAudit.cmd")) {
    $bytes = [System.IO.File]::ReadAllBytes((Join-Path $installerDir $cmdFile))
    for ($i = 0; $i -lt $bytes.Length; $i++) {
        if ($bytes[$i] -eq 0x0A -and ($i -eq 0 -or $bytes[$i - 1] -ne 0x0D)) {
            throw "В файле $cmdFile остался перевод строки LF без CR (смещение $i)."
        }
    }
}

# --- 5. Итог ------------------------------------------------------------------
Write-Host ""
Write-Host "ГОТОВО."
Write-Host ""
Write-Host "  1. Опубликуйте содержимое папки:"
Write-Host "       $siteDir"
Write-Host "     по адресу $BaseUrl"
Write-Host ""
Write-Host "  2. Раздайте пользователям папку:"
Write-Host "       $installerDir"
Write-Host "     Они запускают 'Установить BiblioAudit.cmd' - и всё."
Write-Host ""
Write-Host "  Проверка после публикации:"
Write-Host "       $BaseUrl/src/taskpane/taskpane.html"
