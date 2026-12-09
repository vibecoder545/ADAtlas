<#
    .SYNOPSIS
        Проверка New-ADReport.ps1 без живого домена
    .DESCRIPTION
        Берёт функции прямо из New-ADReport.ps1 и подменяет только командлеты AD заглушками из AdStub.ps1.
        Сбор и отчёт идут настоящим кодом в строгом режиме: малый лес с проблемными случаями и большой лес
        для проверки ограничений. Отчёты сохраняются в tests\out. Код выхода 1, если хоть одна проверка не прошла.
    .NOTES
    ===========================================================================
        Название:       Test-Report.ps1
        Автор:          Vibe Coder
        Организация:
        Изменен:        09.12.2026
        Версия:         1.0.0
    ===========================================================================
#>

#Requires -Version 5.1
Set-StrictMode -Version Latest

#region Конфигурация

$ScriptPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath 'New-ADReport.ps1'
$OutPath    = Join-Path -Path $PSScriptRoot -ChildPath 'out'
$Results    = [System.Collections.Generic.List[object]]::new()

# Ответы на вопросы меню выбора домена: сначала неверный ввод, потом номер
$Answers = [System.Collections.Generic.Queue[string]]::new()

#endregion Конфигурация

#region Функции

# Функция выполняет проверку и запоминает результат
function Invoke-Check
{
    param([string]$Name, [scriptblock]$Test)
    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    try
    {
        & $Test
        $Results.Add([pscustomobject]@{ Name=$Name; Ok=$true; Msg=''; Sec=$timer.Elapsed.TotalSeconds })
        Write-Host -Object ('[ok]   {0} ({1:N1} с)' -f $Name, $timer.Elapsed.TotalSeconds) -ForegroundColor Green
    }
    catch
    {
        $Results.Add([pscustomobject]@{ Name=$Name; Ok=$false; Msg="$_"; Sec=$timer.Elapsed.TotalSeconds })
        Write-Host -Object ('[fail] {0}: {1}' -f $Name, $_) -ForegroundColor Red
    }
}

# Функция прерывает проверку, если условие ложно
function Assert-True
{
    param([bool]$Condition, [string]$Message)
    if (-not $Condition) { throw $Message }
}

# Функция подменяет Read-Host: отвечает из очереди $Answers
function Read-Host
{
    param([string]$Prompt)
    $Answers.Dequeue()
}

#endregion Функции

#region Загрузка

# Из скрипта берутся все функции и настройки, кроме Main: он требует модуль AD и пишет отчёт
$text = [System.IO.File]::ReadAllText($ScriptPath)
$start = $text.IndexOf('#region Конфигурация')
$end = $text.IndexOf('#region Main')
. ([scriptblock]::Create($text.Substring($start, $end - $start)))
. (Join-Path -Path $PSScriptRoot -ChildPath 'AdStub.ps1')
New-Item -ItemType Directory -Path $OutPath -Force | Out-Null

#endregion Загрузка

#region Проверки

Invoke-Check 'Синтаксис New-ADReport.ps1' `
{
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$errors)
    Assert-True (-not $errors) (@($errors | ForEach-Object -MemberName Message) -join '; ')
}

Invoke-Check 'Малый лес: сбор и отчёт' `
{
    $snap = Get-AdSnapshot -Params @{ Server='dc1' } -Cred @{}
    $names = @($snap.Domains | ForEach-Object -MemberName Name)
    Assert-True ($names.Count -eq 2) "Ожидались 2 домена без bad.corp.local, получено: $($names -join ', ')"
    Assert-True (@($snap.Down) -contains 'DC1') 'DC с ошибкой репликации не попал в недоступные'
    Assert-True (@($snap.Domains[0].Unlinked) -contains 'Orphan') 'GPO без ссылок не найдена'

    $html = New-SummaryHtml $snap
    Assert-True ($html -match '<nav class="top">') 'Нет панели переходов'
    $html | Set-Content -Path (Join-Path -Path $OutPath -ChildPath 'small.html') -Encoding UTF8
    $snap | ConvertTo-Json -Depth 6 | Set-Content -Path (Join-Path -Path $OutPath -ChildPath 'small.json') -Encoding UTF8
}

Invoke-Check 'Участники группы по атрибуту member' `
{
    $members = @(Get-GroupMemberList -GroupDn 'CN=Admins,CN=Builtin,DC=corp,DC=local' -Cred @{})
    $expected =
        'CORP\admin',
        'S-1-5-21-9-9-9-1105 · другой лес',
        'NT AUTHORITY\Authenticated Users · встроенный субъект',
        'ghost · не прочитан',
        'EU\eu admin · через EU\Nested'
    foreach ($item in $expected)
    {
        Assert-True ($members -contains $item) "Нет участника: $item"
    }
    Assert-True ($members.Count -eq $expected.Count) "Лишние или повторные участники: $($members -join ' | ')"
}

Invoke-Check 'Выбор домена' `
{
    $params = @{ Server='dc1' }
    $scope = Select-ScanScope -Params $params -Cred @{} -Domain 'eu.corp.local' 3>$null
    Assert-True ("$($scope.Domains)" -eq 'eu.corp.local') "-Domain eu.corp.local: $($scope.Domains)"

    $scope = Select-ScanScope -Params $params -Cred @{} -Domain '*'
    Assert-True (-not @($scope.Domains).Count) '-Domain * должен выбрать весь лес'

    # Меню: corp.local, eu, bad, затем лес partner.com с корнем под номером 4
    $Answers.Enqueue('x')
    $Answers.Enqueue('4')
    $scope = Select-ScanScope -Params $params -Cred @{} -Domain '' 3>$null 6>$null
    Assert-True ($scope.Server -eq 'partner.com') "Пункт 4 меню: $($scope.Server)"
}

Invoke-Check 'Большой лес: ограничения отчёта' `
{
    $StubSize.Domains = 4
    $StubSize.Users   = 1500
    $StubSize.Comps   = 400
    $StubSize.Ous     = 80
    $StubSize.Sites   = 30
    $snap = Get-AdSnapshot -Params @{ Server='dc1' } -Cred @{}
    Assert-True (@($snap.Domains).Count -eq 6) "Ожидалось 6 доменов: $(@($snap.Domains).Count)"
    Assert-True (@($snap.Sites).Count -eq 32) "Ожидалось 32 сайта: $(@($snap.Sites).Count)"

    # Пользователей без входа больше $ListLimit: список должен обрезаться с пометкой
    $html = New-SummaryHtml $snap
    Assert-True ($html -match 'chip more') 'Длинный список не обрезан'
    $html | Set-Content -Path (Join-Path -Path $OutPath -ChildPath 'big.html') -Encoding UTF8
}

#endregion Проверки

#region Main

$failed = @($Results | Where-Object { -not $_.Ok })
$color = if ($failed.Count) { 'Red' } else { 'Green' }
Write-Host -Object ('Проверок: {0}, не прошло: {1}. Отчёты: {2}' -f $Results.Count, $failed.Count, $OutPath) -ForegroundColor $color
if ($failed.Count) { exit 1 }

#endregion Main
