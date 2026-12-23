# =============================================================================
#  BiblioAudit — автотест собранного шаблона BiblioAudit.dot
# -----------------------------------------------------------------------------
#  Создаёт тестовые документы, загружает шаблон как надстройку и вызывает
#  BiblioAuditProbe — диагностический вход без диалоговых окон.
#  Эталонные значения взяты из JS-версии, проверенной модульными тестами.
# =============================================================================

$ErrorActionPreference = "Stop"

$root   = Split-Path -Parent $MyInvocation.MyCommand.Path
$dot    = Join-Path $root "BiblioAudit.dot"
$sandbox = Join-Path $env:TEMP "biblioaudit-tests"

function Get-ComProperty {
    param($Object, [string] $Name, [object[]] $Arguments = @())
    $r = $Object.GetType().InvokeMember(
        $Name, [System.Reflection.BindingFlags]::GetProperty, $null, $Object, $Arguments)
    Write-Output -NoEnumerate $r
}
function Set-ComProperty {
    param($Object, [string] $Name, $Value)
    [void]$Object.GetType().InvokeMember(
        $Name, [System.Reflection.BindingFlags]::SetProperty, $null, $Object, @($Value))
}
function Invoke-ComMethod {
    param($Object, [string] $Name, [object[]] $Arguments = @())
    $r = $Object.GetType().InvokeMember(
        $Name, [System.Reflection.BindingFlags]::InvokeMethod, $null, $Object, $Arguments)
    Write-Output -NoEnumerate $r
}

if (-not (Test-Path $dot)) { throw "Шаблон не собран: $dot" }
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw "Закройте Word." }

if (Test-Path $sandbox) { Remove-Item $sandbox -Recurse -Force }
New-Item -ItemType Directory -Force -Path $sandbox | Out-Null

# --- Тестовые документы -------------------------------------------------------
$laws = @(
    "Закон Республики Таджикистан о транспорте. — Душанбе, 2007. — 48 с.",
    "Закон Республики Таджикистан о безопасности транспорта. — Душанбе, 2012. — 36 с.",
    "Закон Республики Таджикистан об автомобильных дорогах. — Душанбе, 2009. — 52 с."
)

$docs = @{}

# T1 — одноязычный, эталон из test-core.js
$t1 = @(
    "Введение",
    "Первый тезис опирается на классические работы [1, 4, 8].",
    "Второй тезис подкреплён массивом источников [3–12].",
    "Третий тезис ссылается на отсутствующую позицию [99] и на [2, с. 47].",
    "Четвёртый тезис: см. [1] повторно, а также [4-6].",
    "Список литературы"
)
1..14 | ForEach-Object { $t1 += "$_. Автор $_. Работа номер $_. — М.: Наука, 20$(9 + $_). — 100 с." }
$docs["T1 одноязычный"] = @{ lines = $t1; expect = @{ refs=14; cited=13; resolved=12; occ=6; dead=2; phantom=1; bulk=1 } }

# T2 — двуязычный, эталон из test-bilingual.js
$t2 = @(
    "ПОВЫШЕНИЕ ДОЛГОВЕЧНОСТИ ДОРОЖНЫХ ПОКРЫТИЙ",
    "Русский текст статьи без внутритекстовых ссылок вообще.",
    "Ещё один абзац русского текста, тоже без ссылок.",
    "Литература"
)
for ($i = 0; $i -lt 3; $i++) { $t2 += "$($i + 1). $($laws[$i])" }
$t2 += @(
    "IMPROVING ROAD PAVEMENT DURABILITY",
    "Overloaded vehicles are the main causes of road deterioration [1].",
    "Weighing control systems reduce damage [2, 3] and extend service life.",
    "Legal basis is established by national transport law [1-3]."
)
# tail=5, а не 4 как в JS-эталоне: Word всегда держит в конце документа
# служебный пустой абзац, которого нет в синтетической модели абзацев.
$docs["T2 двуязычный"] = @{ lines = $t2; expect = @{ refs=3; cited=3; resolved=3; occ=3; dead=0; phantom=0; bulk=0; tail=5 } }

# T3 — трёхъязычный (замер текущего поведения, эталона пока нет)
$t3 = @(
    "ПОВЫШЕНИЕ ДОЛГОВЕЧНОСТИ ДОРОЖНЫХ ПОКРЫТИЙ",
    "Перегруженные средства разрушают дорожное полотно [1]. База закреплена законодательно [2, 3].",
    "Список литературы"
)
for ($i = 0; $i -lt 3; $i++) { $t3 += "$($i + 1). $($laws[$i])" }
$t3 += @(
    "IMPROVING ROAD PAVEMENT DURABILITY",
    "Overloaded vehicles are the main cause of road deterioration [1] and [2].",
    "References"
)
for ($i = 0; $i -lt 3; $i++) { $t3 += "$($i + 1). Law of the Republic of Tajikistan number $($i + 1). Dushanbe, 20$(10 + $i)." }
$t3 += @(
    "БАЛАНД БАРДОШТАНИ УСТУВОРИИ РОҲҲО",
    "Дар ин мақола масъалаҳои устувории роҳҳои автомобилгард баррасӣ мешаванд [1].",
    "Рӯйхати адабиёт",
    "1. Қонуни Ҷумҳурии Тоҷикистон дар бораи нақлиёт. — Душанбе, 2007.",
    "2. Қонуни Ҷумҳурии Тоҷикистон дар бораи бехатарии нақлиёт. — Душанбе, 2012."
)
# ru цитирует 1,2,3 -> мёртвых 0; en цитирует 1,2 -> мёртв 3; tj цитирует 1 -> мёртв 2.
# Списки ru(3) и tj(2) расходятся по объёму -> одно межъязыковое замечание.
# digest = ссылок:записей:мёртвых:фантомов (слова не проверяем — счёт разнится)
$docs["T3 трёхъязычный"] = @{
    lines  = $t3
    expect = @{ lists=3; refs=8; cited=3; occ=5; dead=2; phantom=0; cross=1 }
    digest = @{ ru='2:3:0:0'; en='2:3:1:0'; tj='1:2:1:0' }
}

# T4 — автонумерованный список
$t4 = @(
    "Текст статьи со ссылками [1] и [2] на источники.",
    "Список литературы"
)
$docs["T4 автонумерация"] = @{ lines = $t4; autoNumberFrom = 3; extra = $laws; expect = @{ refs=3; cited=2; dead=1; phantom=0 } }

# T5 — библиометрия. Те же записи, что в JS-наборе test-biblio.js, чтобы
# сверить реализации напрямую. Годы относительны текущему, чтобы тест не
# устаревал. Запись 9 — фамилия Woskowski: «wos» внутри слова не должен
# считаться пометкой Web of Science. Восемь датированных лет, медиана —
# полусумма Y-4 и Y-3, округление вверх даёт Y-3.
$Y = (Get-Date).Year
$t5 = @(
    "Текст статьи со ссылками [1], [2], [3], [4], [5], [6], [7], [8].",
    "Список литературы",
    "1. Иванов И. И. Методология. — М.: Наука, $Y. — 320 с.",
    "2. Петров П. П. Цифровизация. — СПб.: Питер, $($Y - 2).",
    "3. Smith J. Road durability. Journal of Roads, $($Y - 1). doi:10.1016/j.jr.2024.101234",
    "4. Brown A. Weighing systems. Transport Research, $($Y - 7). https://doi.org/10.1234/tr.5678",
    "5. Сидоров С. С. Анализ данных. — М.: ДМК, $($Y - 12).",
    "6. Old K. Ancient work. Some Journal, $($Y - 30).",
    "7. Кузнецов К. К. Без года издания. — М.: МИФИ.",
    "8. Lee H. Indexed paper. Journal (Scopus, Web of Science), $($Y - 3). doi:10.9999/x.1",
    "9. Woskowski P. Pavement surface texture. Road Journal, $($Y - 4)."
)
$docs["T5 библиометрия"] = @{
    lines  = $t5
    expect = @{
        refs = 9; dated = 8; oldest = ($Y - 30); newest = $Y; median = ($Y - 3)
        recent5 = 5; recent10 = 6; doi = 3; enref = 5; endoi = 3; ruref = 4
        scopus = 1; wos = 1
    }
}

# --- Прогон -------------------------------------------------------------------
$word = $null
$results = @{}

try {
    $word = New-Object -ComObject Word.Application
    Set-ComProperty $word "Visible" $false
    Set-ComProperty $word "DisplayAlerts" 0

    $addins = Get-ComProperty $word "AddIns"
    [void](Invoke-ComMethod $addins "Add" @([string]$dot, $true))
    Write-Host "Шаблон загружен как надстройка."
    Write-Host ""

    $documents = Get-ComProperty $word "Documents"

    foreach ($name in ($docs.Keys | Sort-Object)) {
        $spec = $docs[$name]
        $doc = Invoke-ComMethod $documents "Add" @()
        $content = Get-ComProperty $doc "Content"

        foreach ($line in $spec.lines) {
            [void](Invoke-ComMethod $content "InsertAfter" @([string]($line + "`r")))
        }

        if ($spec.autoNumberFrom) {
            foreach ($line in $spec.extra) {
                [void](Invoke-ComMethod $content "InsertAfter" @([string]($line + "`r")))
            }
            $paras = Get-ComProperty $doc "Paragraphs"
            $count = Get-ComProperty $paras "Count"
            for ($p = $spec.autoNumberFrom; $p -le $count; $p++) {
                $par = Invoke-ComMethod $paras "Item" @([int]$p)
                $rng = Get-ComProperty $par "Range"
                $lf  = Get-ComProperty $rng "ListFormat"
                [void](Invoke-ComMethod $lf "ApplyNumberDefault" @())
            }
        }

        $path = Join-Path $sandbox (($name -replace '\s+', '_') + ".docx")
        [void](Invoke-ComMethod $doc "SaveAs" @([string]$path, [int]16))

        $probe = Invoke-ComMethod $word "Run" @([string]"BiblioAuditProbe")
        $results[$name] = $probe

        [void](Invoke-ComMethod $doc "Close" @([int]0))
    }
}
finally {
    if ($word) {
        try { [void](Invoke-ComMethod $word "Quit" @([int]0)) } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# --- Сверка -------------------------------------------------------------------
$fail = 0

foreach ($name in ($results.Keys | Sort-Object)) {
    $raw = [string]$results[$name]
    Write-Host "=== $name ==="

    if ($raw -notlike "OK|*") {
        Write-Host "  ОШИБКА: $raw"
        $fail++
        continue
    }

    $fields = @{}
    foreach ($part in ($raw -split '\|')) {
        if ($part -match '^(\w+)=(.*)$') { $fields[$matches[1]] = $matches[2] }
    }

    Write-Host ("  refs={0} cited={1} resolved={2} occ={3} dead={4} phantom={5} bulk={6} tail={7} score={8}" -f `
        $fields.refs, $fields.cited, $fields.resolved, $fields.occ, $fields.dead, `
        $fields.phantom, $fields.bulk, $fields.tail, $fields.score)
    Write-Host ("  списков={0} секций={1} расхождений={2}" -f `
        $fields.lists, $fields.sections, $fields.cross)
    Write-Host "  языки (слов:ссылок:записей:мёртвых:фантомов) ru=$($fields.ru) en=$($fields.en) tj=$($fields.tj)"
    Write-Host "  метод='$($fields.method)'  номера='$($fields.numbers)'"

    $spec = $docs[$name]
    $expect = $spec.expect
    if (-not $expect) { Write-Host "  (эталона нет — замер текущего поведения)"; Write-Host ""; continue }

    foreach ($key in ($expect.Keys | Sort-Object)) {
        $got = [int]$fields[$key]
        $want = [int]$expect[$key]
        if ($got -ne $want) {
            Write-Host "  FAIL $key : получено $got, ожидалось $want"
            $fail++
        }
    }

    if ($spec.digest) {
        foreach ($lang in ($spec.digest.Keys | Sort-Object)) {
            $parts = ([string]$fields[$lang]) -split ':'
            $got = ($parts[1..4]) -join ':'
            $want = [string]$spec.digest[$lang]
            if ($got -ne $want) {
                Write-Host "  FAIL digest.$lang : получено $got, ожидалось $want"
                $fail++
            }
        }
    }
    Write-Host ""
}

Write-Host ""
if ($fail -eq 0) { Write-Host "ВСЕ ПРОВЕРКИ ПРОЙДЕНЫ" } else { Write-Host "$fail РАСХОЖДЕНИЙ" }
exit $(if ($fail) { 1 } else { 0 })
