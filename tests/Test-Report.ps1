<#
    .SYNOPSIS
        Проверка New-ADReport.ps1 без живого домена
    .DESCRIPTION
        Берёт функции прямо из New-ADReport.ps1 и подменяет только командлеты AD заглушками из AdStub.ps1.
        Сбор и отчёт идут настоящим кодом в строгом режиме на двух компаниях: малой и холдинге с типичными
        проблемами. Отчёты сохраняются в tests\out. Код выхода 1, если хоть одна проверка не прошла.
    .NOTES
    ===========================================================================
        Название:       Test-Report.ps1
        Автор:          Vibe Coder
        Организация:
        Изменен:        10.12.2026
        Версия:         1.1.0
    ===========================================================================
#>

#Requires -Version 5.1
Set-StrictMode -Version Latest

#region Конфигурация

$ScriptPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath 'New-ADReport.ps1'
$OutPath    = Join-Path -Path $PSScriptRoot -ChildPath 'out'
$Results    = [System.Collections.Generic.List[object]]::new()
$Big        = $null

# Ответы на вопросы меню выбора домена: сначала неверный ввод, потом номер
$Answers = [System.Collections.Generic.Queue[string]]::new()

# Меню стрелками: включено ли оно и какие клавиши «нажимаются»
$MenuKeys = $false
$MenuQueue = [System.Collections.Generic.Queue[string]]::new()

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

# Подмены консоли меню идут после загрузки скрипта, иначе их перекроют его функции с теми же именами

# Функция подменяет проверку консоли: меню стрелками включается переменной $MenuKeys
function Test-MenuKeys
{
    $MenuKeys
}

# Функция подменяет чтение клавиши: берёт следующую из очереди $MenuQueue
function Read-MenuKey
{
    $MenuQueue.Dequeue()
}

#endregion Загрузка

#region Проверки

Invoke-Check 'Синтаксис New-ADReport.ps1' `
{
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$errors)
    Assert-True (-not $errors) (@($errors | ForEach-Object -MemberName Message) -join '; ')
}

Invoke-Check 'Малая компания: сбор и отчёт' `
{
    Set-StubForest Small
    $snap = Get-AdSnapshot -Params @{ Server='alpha.local' } -Cred @{}
    Assert-True (@($snap.Domains).Count -eq 1) 'Ожидался один домен'
    Assert-True (@($snap.DCs).Count -eq 3) "Ожидалось 3 DC: $(@($snap.DCs).Count)"
    Assert-True ($snap.RecycleBin -eq $false) 'Корзина AD должна быть выключена'
    Assert-True (@($snap.Ca).Count -eq 1) 'Корневой CA, который сам выдаёт сертификаты, должен быть один'

    # Без доверий и с одним доменом выбирать нечего: меню не показывается
    $scope = Select-ScanScope -Params @{ Server='alpha.local' } -Cred @{} -Domain ''
    Assert-True (-not @($scope.Domains).Count) 'Для одного домена меню не нужно'

    $html = New-SummaryHtml $snap
    Assert-True ($html -match '<nav class="top">') 'Нет панели переходов'
    Assert-True ($html -notmatch '<details[^>]*open') 'В отчёте малой компании есть блоки, раскрытые по умолчанию'
    $html | Set-Content -Path (Join-Path -Path $OutPath -ChildPath 'small.html') -Encoding UTF8
}

Invoke-Check 'Холдинг: сбор' `
{
    Set-StubForest Big
    $script:Big = Get-AdSnapshot -Params @{ Server='holding.local' } -Cred @{} 3>$null
    $names = @($Big.Domains | ForEach-Object -MemberName Name)
    Assert-True ($names.Count -eq 7) "Ожидалось 7 доменов без недоступного dmz: $($names -join ', ')"
    Assert-True (@($Big.Down) -contains 'eu-dc05.eu.holding.local') 'Недоступный DC не найден'
    Assert-True ($Big.Fail['ru-dc05.ru.holding.local'] -eq 7) 'Ошибки репликации RU-DC05 не найдены'

    # DC01 есть и в retail, и в shop: ошибки одного не должны достаться другому
    Assert-True ($Big.Fail['dc01.retail.local'] -eq 3) 'Ошибки репликации DC01 в retail.local не найдены'
    Assert-True (-not $Big.Fail.ContainsKey('dc01.shop.retail.local')) 'Ошибки DC01 из retail.local приписаны DC01 из shop'
    $shopConn = @($Big.Conns | Where-Object { $_.To -eq 'dc01.shop.retail.local' -or $_.From -eq 'dc01.shop.retail.local' })
    Assert-True ($shopConn.Count -gt 0) 'Соединения DC01 из shop.retail.local потеряны'

    # Отказ в доступе к репликации — не недоступность: DC отвечает по ADWS
    Assert-True (@($Big.NoRepl) -contains 'us-dc03.us.holding.local') 'DC без прав на чтение репликации не найден'
    Assert-True (-not (@($Big.Down) -contains 'us-dc03.us.holding.local')) 'DC без прав на чтение репликации назван недоступным'

    # gMSA — не компьютеры; LTSB 2016 и Windows 11 23H2 различаются по сборке
    $hosts = @($Big.OsHosts.Values | ForEach-Object { $_ })
    Assert-True (-not @($hosts | Where-Object { $_ -like '*gmsa-*' }).Count) 'Учётки gMSA посчитаны компьютерами'
    Assert-True ($Big.OsHosts.ContainsKey('Windows 10 2016 LTSB 1607')) "Нет выпуска LTSB 2016: $($Big.OsHosts.Keys -join ', ')"
    Assert-True (Test-OldOs 'Windows 10 2016 LTSB 1607') 'LTSB 2016 должна быть без поддержки'
    Assert-True (-not (Test-OldOs 'Windows 10 LTSC 1809')) 'LTSC 2019 ещё поддерживается'
    Assert-True (Test-OldOs 'Windows 11 23H2') 'Windows 11 23H2 должна быть без поддержки'
    Assert-True (@($Big.Subnets | Where-Object { -not $_.Site }).Count -eq 2) 'Ожидались 2 подсети без сайта'
    Assert-True (@($Big.Ca).Count -eq 3) 'Ожидались корневой и два выдающих CA'
}

Invoke-Check 'Холдинг: участники групп' `
{
    $members = @(($Big.Priv | Where-Object { $_.Domain -eq 'HOLDING' -and $_.Group -eq 'Domain Admins' }).Members)
    $expected =
        'HOLDING\Administrator',
        'HOLDING\svc.legacy · основная группа',
        'HOLDING\adm.ivanov · через HOLDING\GRP-Tier0-Admins',
        'HOLDING\adm.lee · через HOLDING\GRP-Helpdesk-Admins',
        'EU\adm.schmidt · через HOLDING\GRP-Tier0-Admins',
        'adm.dmz · не прочитан · через HOLDING\GRP-Tier0-Admins',
        'S-1-5-21-3623811015-3361044348-30300820-1107 · другой лес · через HOLDING\GRP-Tier0-Admins'
    foreach ($item in $expected)
    {
        Assert-True ($members -contains $item) "Нет участника: $item"
    }
    Assert-True ($members.Count -eq $expected.Count) "Лишние или повторные участники: $($members -join ' | ')"
}

Invoke-Check 'Холдинг: выбор домена' `
{
    $params = @{ Server='holding.local' }
    $scope = Select-ScanScope -Params $params -Cred @{} -Domain 'eu.holding.local' 3>$null
    Assert-True ("$($scope.Domains)" -eq 'eu.holding.local') "-Domain eu.holding.local: $($scope.Domains)"

    $scope = Select-ScanScope -Params $params -Cred @{} -Domain '*'
    Assert-True (-not @($scope.Domains).Count) '-Domain * должен выбрать весь лес'

    # В меню номер домена доверенного леса берётся из того же списка, что видит пользователь
    $choices = @(Get-ScanChoice -Params $params -Cred @{} 3>$null)
    $index = [array]::IndexOf(@($choices | ForEach-Object -MemberName Title), 'kz.partner.com')
    Assert-True ($index -gt 0) 'В меню нет домена доверенного леса'
    $Answers.Enqueue('x')
    $Answers.Enqueue("$index")
    $scope = Select-ScanScope -Params $params -Cred @{} -Domain '' 3>$null 6>$null
    Assert-True ($scope.Server -eq 'kz.partner.com') "Выбран не тот пункт: $($scope.Server)"
}

Invoke-Check 'Холдинг: меню стрелками' `
{
    $params = @{ Server='holding.local' }
    $choices = @(Get-ScanChoice -Params $params -Cred @{} 3>$null)
    $index = [array]::IndexOf(@($choices | ForEach-Object -MemberName Title), 'kz.partner.com')
    $script:MenuKeys = $true
    try
    {
        # Вниз до домена доверенного леса, лишняя стрелка вверх и обратно, Enter
        foreach ($k in (@('DownArrow') * $index) + 'UpArrow', 'DownArrow', 'Enter')
        {
            $MenuQueue.Enqueue($k)
        }
        $scope = Select-ScanScope -Params $params -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True ($scope.Server -eq 'kz.partner.com') "Стрелками выбран не тот пункт: $($scope.Server)"

        # Стрелка вверх с первого пункта ведёт на последний; Enter на первом — весь лес
        $MenuQueue.Enqueue('UpArrow')
        $MenuQueue.Enqueue('Enter')
        $scope = Select-ScanScope -Params $params -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True ($scope.Title -eq $choices[-1].Title) "Вверх с первого пункта: $($scope.Title)"
        $MenuQueue.Enqueue('Enter')
        $scope = Select-ScanScope -Params $params -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True (-not @($scope.Domains).Count) 'Первый пункт должен выбрать весь лес'

        # Esc — выход без сбора
        $MenuQueue.Enqueue('Escape')
        $scope = Select-ScanScope -Params $params -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True ($null -eq $scope) 'Esc должен отменить выбор'
    }
    finally
    {
        $script:MenuKeys = $false
        $MenuQueue.Clear()
    }
}

Invoke-Check 'Холдинг: отчёт' `
{
    $html = New-SummaryHtml $Big
    Assert-True ($html -match 'id="gpo"') 'Нет раздела GPO'
    Assert-True ($html -match 'Контроллеры недоступны') 'Нет замечания о недоступном DC'
    Assert-True ($html -match 'Репликация не прочитана') 'Нет замечания о DC без прав на чтение репликации'
    Assert-True (([regex]::Matches($html, 'class="h">DC01</text>')).Count -eq 2) 'На схеме репликации должно быть два разных DC01'

    # Схемы: у каждой своя легенда, увеличенный вид с кнопкой закрытия и подсказкой
    $svgCount = ([regex]::Matches($html, '<figure class="dia card">')).Count
    $legendCount = ([regex]::Matches($html, '<ul class="lgd">')).Count
    Assert-True ($svgCount -eq 5) "Ожидалось 5 схем: $svgCount"
    Assert-True ($legendCount -eq $svgCount) "Легенд $legendCount на $svgCount схем"
    Assert-True ($html -match '<button class="close"') 'Нет кнопки закрытия увеличенной схемы'
    Assert-True ($html -match '<p class="hint">') 'Нет подсказки управления'
    Assert-True ($html -match '<button class="lgh"') 'Обозначения нельзя свернуть'

    # Длинное имя сайта, оставшееся с установки леса, помещается в блок целиком
    Assert-True ($html -match 'class="h">Default-First-Site-Name</text>') 'Имя сайта Default-First-Site-Name обрезано на схеме'

    # Прокручиваемая таблица: правило без верхнего отступа должно идти после общего правила карточек, иначе
    # отступ вернётся и строки будут видны над прилипшим заголовком
    $cardRule = $html.LastIndexOf('.card { ')
    $tallRule = $html.IndexOf('.card.tall { max-height: 520px; overflow: auto; padding-top: 0; }')
    Assert-True ($tallRule -gt $cardRule) 'Отступ над заголовком прокручиваемой таблицы перекрыт стилем карточек'

    # У каждой карточки с раскрывающимися строками есть кнопки «развернуть всё · свернуть»
    $cards = @([regex]::Split($html, '(?=<div class="card|<figure class="dia card)') | Where-Object { $_ -match '^<(div|figure) class="(dia )?card' })
    $noButtons = @($cards | Where-Object { $_ -match '<details' -and $_ -notmatch 'data-all=' } | ForEach-Object { $_.Substring(0, [math]::Min(80, $_.Length)) })
    Assert-True (-not $noButtons.Count) "Карточки без кнопок разворота: $($noButtons -join ' | ')"


    # Плитки «Коротко»: в разметке их число, чтобы раскладка делила их на ровные ряды
    $tileCount = ([regex]::Matches($html, 'class="card kpi')).Count
    Assert-True ($html -match ('<div class="grid kpis" style="--n:{0};' -f $tileCount)) "Число плиток в разметке не совпадает с $tileCount"

    # Всё, что сворачивается, по умолчанию свёрнуто
    Assert-True ($html -notmatch '<details[^>]*open') 'Есть блоки, раскрытые по умолчанию'

    # Тема: светлая по умолчанию, тёмная только переключателем
    Assert-True ($html -match '<input type="checkbox" id="dark">') 'Нет переключателя тёмной темы'
    Assert-True (-not ($html -match 'prefers-color-scheme')) 'Тёмная тема не должна включаться сама'

    # Свёрнутые по умолчанию блоки и колонки замечаний
    # Списки ОС и групп видны сразу, без общего разворота; раскрываются только отдельные строки
    Assert-True ($html -match 'class="card osc"><div class="head">.*?</div><div class="note">Всего ОС: [^<]*</div><div class="ou os">') 'Список ОС спрятан или без сводки'
    Assert-True ($html -match 'class="card privc"><div class="head">.*?</div><div class="note">Групп: [^<]*</div><div class="ou priv"') 'Таблица групп спрятана или без сводки'
    $html | Set-Content -Path (Join-Path -Path $OutPath -ChildPath 'big.html') -Encoding UTF8
}

#endregion Проверки

#region Main

$failed = @($Results | Where-Object { -not $_.Ok })
$color = if ($failed.Count) { 'Red' } else { 'Green' }
Write-Host -Object ('Проверок: {0}, не прошло: {1}. Отчёты: {2}' -f $Results.Count, $failed.Count, $OutPath) -ForegroundColor $color
if ($failed.Count) { exit 1 }

#endregion Main
