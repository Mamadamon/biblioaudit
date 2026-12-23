# =============================================================================
#  BiblioAudit — сборка шаблона BiblioAudit.dot из VBA-исходника
# -----------------------------------------------------------------------------
#  Запускается ОДИН РАЗ на машине разработчика. Конечным пользователям
#  требуется только готовый .dot — никаких настроек безопасности.
#
#  Требование: в Word должен быть включён параметр
#    Файл → Параметры → Центр управления безопасностью →
#    Параметры центра управления безопасностью → Параметры макросов →
#    [x] Доверять доступ к объектной модели проектов VBA
#
#  Формат вывода — двоичный шаблон 97-2003 (.dot), он загружается всеми
#  версиями Word от 97 до 365.
#
# -----------------------------------------------------------------------------
#  Три особенности, из-за которых сборка выглядит сложнее, чем ожидаешь:
#
#  1. Позднее связывание (IDispatch) вместо $word.Visible = $false.
#     На машинах с рассогласованной регистрацией типовых библиотек Office
#     типизированный доступ падает с TYPE_E_ELEMENTNOTFOUND.
#
#  2. Кодировка .bas подбирается перебором с проверкой результата.
#     VBE читает импортируемый файл в текущей ANSI-странице процесса (GetACP).
#     При включённой опции Windows «Бета: использовать Юникод UTF-8» это 65001,
#     иначе — 1251. Причём UTF-8 нужен строго БЕЗ BOM: метка порядка байтов
#     ломает первую строку Attribute VB_Name, и модуль получает имя Module1.
#
#  3. Запись во временный файл, а не сразу в BiblioAudit.dot.
#     Целевой файл может быть загружен Word как надстройка; запись поверх
#     открытого файла портит проект VBA.
# =============================================================================

$ErrorActionPreference = "Stop"

$root      = Split-Path -Parent $MyInvocation.MyCommand.Path
$basUtf8   = Join-Path $root "src\modBiblioAudit.bas"
$basTemp   = Join-Path $env:TEMP "modBiblioAudit.import.bas"
$outDot    = Join-Path $root "BiblioAudit.dot"
$stagedDot = Join-Path $env:TEMP "BiblioAudit.staged.dot"

# Литералы, по которым проверяется целостность кириллицы после импорта.
$requiredLiterals = @("по заголовку раздела", "список литературы", "руйхати адабиет")

# --- Помощники позднего связывания -------------------------------------------
#  Write-Output -NoEnumerate обязателен: COM-коллекции (Documents, VBComponents)
#  реализуют IEnumerable, и PowerShell разворачивает их при возврате из функции.
#  Пустая коллекция при этом превращается в $null, непустая — в набор элементов.
function Get-ComProperty {
    param($Object, [string] $Name, [object[]] $Arguments = @())
    $result = $Object.GetType().InvokeMember(
        $Name, [System.Reflection.BindingFlags]::GetProperty, $null, $Object, $Arguments)
    Write-Output -NoEnumerate $result
}

function Set-ComProperty {
    param($Object, [string] $Name, $Value)
    [void]$Object.GetType().InvokeMember(
        $Name, [System.Reflection.BindingFlags]::SetProperty, $null, $Object, @($Value))
}

function Invoke-ComMethod {
    param($Object, [string] $Name, [object[]] $Arguments = @())
    $result = $Object.GetType().InvokeMember(
        $Name, [System.Reflection.BindingFlags]::InvokeMethod, $null, $Object, $Arguments)
    Write-Output -NoEnumerate $result
}

# --- Одна попытка сборки в заданной кодировке --------------------------------
function Invoke-BuildAttempt {
    param(
        [Parameter(Mandatory = $true)] [System.Text.Encoding] $Encoding,
        [Parameter(Mandatory = $true)] [string] $Label
    )

    Write-Host ""
    Write-Host "Попытка: $Label"

    $text = [System.IO.File]::ReadAllText($basUtf8, [System.Text.Encoding]::UTF8)
    [System.IO.File]::WriteAllText($basTemp, $text, $Encoding)

    $word   = $null
    $tpl    = $null
    $closed = $false
    $ok     = $false

    try {
        $word = New-Object -ComObject Word.Application
        Set-ComProperty $word "Visible" $false
        Set-ComProperty $word "DisplayAlerts" 0

        # Documents.Add без аргументов: необязательные параметры при позднем
        # связывании дают DISP_E_TYPEMISMATCH. Шаблоном файл станет при SaveAs.
        $documents = Get-ComProperty $word "Documents"
        $tpl = Invoke-ComMethod $documents "Add" @()

        $project = Get-ComProperty $tpl "VBProject"
        try { Set-ComProperty $project "Name" "BiblioAudit" } catch { }

        # Import возвращает созданный VBComponent: VBComponents.Item при позднем
        # связывании не диспатчится ни как метод, ни как свойство.
        $components = Get-ComProperty $project "VBComponents"
        $module = Invoke-ComMethod $components "Import" @([string]$basTemp)
        if (-not $module) { throw "Import не вернул компонент." }

        # Имя берётся из строки Attribute VB_Name. Если кодировка неверна,
        # эта строка не разбирается и модуль получает имя Module1.
        $moduleName = [string](Get-ComProperty $module "Name")
        if ($moduleName -ne "modBiblioAudit") {
            Write-Host "  имя модуля '$moduleName' вместо 'modBiblioAudit' — кодировка не подошла"
            return $false
        }

        $codeModule = Get-ComProperty $module "CodeModule"
        $lineCount  = Get-ComProperty $codeModule "CountOfLines"

        # CodeModule.Lines(Start, Count) — параметризованное свойство, не метод.
        $code = [string](Get-ComProperty $codeModule "Lines" @([int]1, [int]$lineCount))

        foreach ($literal in $requiredLiterals) {
            if (-not $code.Contains($literal)) {
                Write-Host "  литерал «$literal» повреждён — кодировка не подошла"
                return $false
            }
        }

        Write-Host "  модуль '$moduleName', $lineCount строк, литералы целы"

        if (Test-Path $stagedDot) { Remove-Item $stagedDot -Force }
        [void](Invoke-ComMethod $tpl "SaveAs" @([string]$stagedDot, [int]1))
        [void](Invoke-ComMethod $tpl "Close" @([int]0))
        $closed = $true
        $tpl = $null
        $ok = $true
    }
    finally {
        if ($tpl -and -not $closed) {
            try { [void](Invoke-ComMethod $tpl "Close" @(0)) } catch { }
        }
        if ($word) {
            try { [void](Invoke-ComMethod $word "Quit" @(0)) } catch { }
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch { }
        }
        Remove-Item $basTemp -Force -ErrorAction SilentlyContinue
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }

    return $ok
}

# --- 0. Предполётные проверки -------------------------------------------------
if (-not (Test-Path $basUtf8)) { throw "Не найден исходник: $basUtf8" }

# Синтаксические пределы VBA. Нарушение даёт при импорте невнятное
# 0x800A9D00, поэтому проверяем заранее и называем строку.
$srcLines = [System.IO.File]::ReadAllLines($basUtf8, [System.Text.Encoding]::UTF8)
$run = 0; $runStart = 0
for ($n = 0; $n -lt $srcLines.Length; $n++) {
    $line = $srcLines[$n]
    if ($line.Length -gt 1023) {
        throw "Строка $($n + 1) длиннее 1023 символов — предел VBA."
    }
    if ($line.TrimEnd().EndsWith(" _")) {
        if ($run -eq 0) { $runStart = $n + 1 }
        $run++
        if ($run -gt 24) {
            throw "Оператор со строки $runStart содержит больше 24 продолжений строки — предел VBA."
        }
    } else {
        $run = 0
    }
}

$effectiveAcp = [System.Text.Encoding]::Default.CodePage
$uiAcp        = [System.Globalization.CultureInfo]::InstalledUICulture.TextInfo.ANSICodePage
Write-Host "ANSI-страница процесса: $effectiveAcp   язык интерфейса: $uiAcp"

$access = (Get-ItemProperty "HKCU:\Software\Microsoft\Office\16.0\Word\Security" `
           -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
if ($access -ne 1) {
    throw "Доступ к объектной модели VBA выключен (AccessVBOM=$access). " +
          "Включите его в Центре управления безопасностью Word и повторите."
}

if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    throw "Microsoft Word запущен. Закройте все окна Word и повторите."
}

# --- 1. Кандидаты кодировок ---------------------------------------------------
# Порядок: сначала та, что соответствует текущей ANSI-странице, затем вторая.
# UTF-8 обязательно без BOM.
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$ansi      = [System.Text.Encoding]::GetEncoding([int]$uiAcp)

if ($effectiveAcp -eq 65001) {
    $candidates = @(
        @{ Encoding = $utf8NoBom; Label = "UTF-8 без BOM" },
        @{ Encoding = $ansi;      Label = "CP$uiAcp" }
    )
} else {
    $candidates = @(
        @{ Encoding = $ansi;      Label = "CP$uiAcp" },
        @{ Encoding = $utf8NoBom; Label = "UTF-8 без BOM" }
    )
}

# --- 2. Сборка с автоподбором -------------------------------------------------
$built = $false
foreach ($candidate in $candidates) {
    if (Invoke-BuildAttempt -Encoding $candidate.Encoding -Label $candidate.Label) {
        $built = $true
        Write-Host "  -> кодировка подошла: $($candidate.Label)"
        break
    }
    Start-Sleep -Seconds 2
}

if (-not $built) {
    throw "Ни одна из кодировок не дала корректного импорта. " +
          "Проверьте язык интерфейса Office и опцию UTF-8 в параметрах системы."
}

# --- 3. Перенос на целевое место (Word уже закрыт) ---------------------------
Start-Sleep -Seconds 2
if (Test-Path $outDot) { Remove-Item $outDot -Force }
Move-Item $stagedDot $outDot -Force

Write-Host ""
Write-Host "ГОТОВО: $outDot"
Write-Host "Размер: $((Get-Item $outDot).Length) байт"
