<#
    .SYNOPSIS
        Проверка New-ADAtlas.ps1 без живого домена
    .DESCRIPTION
        Берёт функции прямо из New-ADAtlas.ps1 и подменяет только обращения к сети заглушками из AdStub.ps1.
        Сбор и отчёт идут настоящим кодом в строгом режиме на двух компаниях: малой и холдинге с типичными
        проблемами. Отчёты сохраняются в tests\out\small и tests\out\holding. Код выхода 1, если хоть одна проверка не прошла.
    .NOTES
    ===========================================================================
        Название:       Test-Report.ps1
        Автор:          Vibe Coder
        Организация:
        Изменен:        14.12.2026
        Версия:         2.0.0
    ===========================================================================
#>

#Requires -Version 5.1
Set-StrictMode -Version Latest

#region Конфигурация

$ScriptPath = Join-Path -Path (Split-Path -Path $PSScriptRoot -Parent) -ChildPath 'New-ADAtlas.ps1'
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

# Функция сохраняет отчёт как настоящий запуск: папка с index.html и data.json
function Save-TestReport
{
    param([string]$Name, $Snap, [string]$Html)
    $dir = (New-Item -ItemType Directory -Force -Path (Join-Path -Path $OutPath -ChildPath $Name)).FullName
    $Html | Set-Content -Path (Join-Path -Path $dir -ChildPath 'index.html') -Encoding UTF8
    $json = $Snap | ConvertTo-Json -Depth 6
    [System.IO.File]::WriteAllText((Join-Path -Path $dir -ChildPath 'data.json'), $json, [System.Text.UTF8Encoding]::new($false))
}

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

# Из скрипта берутся все функции и настройки, кроме Main: он ищет DC в сети и пишет отчёт
$ScriptText  = [System.IO.File]::ReadAllText($ScriptPath)
$RegionStart = $ScriptText.IndexOf('#region Конфигурация')
$RegionEnd   = $ScriptText.IndexOf('#region Main')
. ([scriptblock]::Create($ScriptText.Substring($RegionStart, $RegionEnd - $RegionStart)))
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

Invoke-Check 'Синтаксис New-ADAtlas.ps1' `
{
    $errors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$errors)
    Assert-True (-not $errors) (@($errors | ForEach-Object -MemberName Message) -join '; ')
}

Invoke-Check 'Малая компания: сбор и отчёт' `
{
    Set-StubForest Small
    $snap = Get-AdSnapshot -Server 'alpha.local' -Cred @{}
    Assert-True (@($snap.Domains).Count -eq 1) 'Ожидался один домен'
    Assert-True (@($snap.DCs).Count -eq 3) "Ожидалось 3 DC: $(@($snap.DCs).Count)"
    Assert-True ($snap.RecycleBin -eq $false) 'Корзина AD должна быть выключена'
    Assert-True (@($snap.Ca).Count -eq 1) 'Корневой CA, который сам выдаёт сертификаты, должен быть один'

    # Без доверий и с одним доменом выбирать нечего: меню не показывается
    $scope = Select-ScanScope -Server 'alpha.local' -Cred @{} -Domain ''
    Assert-True (-not @($scope.Domains).Count) 'Для одного домена меню не нужно'
    $titles = @(Get-ScanChoice -Server 'alpha.local' -Cred @{} | ForEach-Object -MemberName Title)
    Assert-True (-not @($titles -like 'Все домены*').Count) "Пункт «Все домены леса» при одном домене: $($titles -join ', ')"

    $html = New-SummaryHtml $snap
    Assert-True ($html -match '<nav class="top">') 'Нет панели переходов'

    # Таблица сроков ОС сверена давно: в шапке предупреждение; свежая — предупреждения нет
    Assert-True ($html -notmatch 'Сроки поддержки ОС сверены') 'Предупреждение о старой таблице ОС при свежей сверке'
    $saved = $OsChecked
    $script:OsChecked = (Get-Date).AddYears(-2).ToString('yyyy-MM-dd')
    try { $chips = [string](New-HeaderChips $snap) }
    finally { $script:OsChecked = $saved }
    Assert-True ($chips -match 'chip hot">Сроки поддержки ОС сверены') 'Нет предупреждения о старой таблице сроков ОС'

    # Сайтов два и они связаны: подписи «Сайты без связей» нет
    Assert-True ($html -notmatch 'Сайты без связей</text>') 'Связанные сайты подписаны как сайты без связей'

    # Единственный сайт леса — центральный и без подписи «Сайты без связей»
    $one = $snap.PSObject.Copy()
    $one.Sites = @($snap.Sites | Select-Object -First 1)
    $one.Links = @()
    $svg = [string](New-SitesSvg $one)
    Assert-True ($svg -notmatch 'Сайты без связей</text>') 'Единственный сайт подписан как сайт без связей'
    Assert-True ($svg -match 'class="node root"') 'Единственный сайт не показан центральным'
    Assert-True ($html -notmatch '<details[^>]*open') 'В отчёте малой компании есть блоки, раскрытые по умолчанию'
    Save-TestReport 'small' $snap $html
}

Invoke-Check 'Холдинг: сбор' `
{
    Set-StubForest Big
    $script:Big = Get-AdSnapshot -Server 'holding.local' -Cred @{} 3>$null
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

    # Корневой CA продлён, и первым в AD лежит старый сертификат: в отчёт идёт действующий
    $root = @($Big.Ca | Where-Object { $_.Kind -eq 'root' })
    Assert-True ($root.Count -eq 1 -and $root[0].Days -gt 0) "Корневой CA взят по старому сертификату: $($root.NotAfter)"

    # Снимок целиком ложится в data.json: глубины хватает, вместо данных нет имён типов
    $json = $Big | ConvertTo-Json -Depth 6
    Assert-True ($json -notmatch 'System\.Collections') 'В data.json вместо данных попали имена типов'
    Assert-True (@(($json | ConvertFrom-Json).Domains).Count -eq 7) 'data.json не читается обратно'
}

Invoke-Check 'Холдинг: сбой посреди сбора домена' `
{
    # В us.holding.local не читаются доверия, когда пользователи и компьютеры уже прочитаны
    Set-StubForest Big
    $StubModel.NoTrusts = @('us.holding.local')
    try { $snap = Get-AdSnapshot -Server 'holding.local' -Cred @{} 3>$null }
    finally { $StubModel.NoTrusts = @() }
    $names = @($snap.Domains | ForEach-Object -MemberName Name)
    Assert-True ($names -notcontains 'us.holding.local') 'Домен со сбоем попал в таблицу доменов'
    Assert-True (@($snap.Skipped | Where-Object { $_ -like 'us.holding.local:*' }).Count -eq 1) 'Сбой домена не записан'

    # Итоги сходятся с таблицей доменов: от домена со сбоем ничего не осталось
    $users = $snap.Users.Active + $snap.Users.Stale + $snap.Users.Disabled
    $byDomain = Get-Sum @($snap.Domains | ForEach-Object -MemberName Users)
    Assert-True ($users -eq $byDomain) "Пользователей в итогах $users, по доменам $byDomain"
    Assert-True (-not @($snap.DCs | Where-Object { $_.Domain -eq 'us.holding.local' }).Count) 'DC домена со сбоем остались в таблице'
    Assert-True (-not @($snap.Priv | Where-Object { $_.Domain -eq 'US' }).Count) 'Группы домена со сбоем остались в отчёте'

    $html = New-SummaryHtml $snap
    Assert-True ($html -match 'Домены не прочитаны') 'Нет замечания о непрочитанном домене'
}

Invoke-Check 'Холдинг: один домен' `
{
    $eu = Get-AdSnapshot -Server 'holding.local' -Cred @{} -Only 'eu.holding.local' 3>$null
    Assert-True (@($eu.Domains).Count -eq 1) 'Ожидался один домен'

    # Реплики разделов считаются только на DC выбранного домена, зон чужих доменов нет
    $card = [string](New-PartitionCard $eu)
    Assert-True ($card -notmatch 'DomainDnsZones\.(<wbr>)?(ru|asia|us|retail|shop|holding)') 'Показаны зоны невыбранных доменов'
    $counts = @([regex]::Matches($card, '<span class="n">(\d+) / (\d+)</span>'))
    Assert-True ($counts.Count -gt 0) 'Нет разделов приложений'
    foreach ($c in $counts)
    {
        $have = [int]$c.Groups[1].Value
        $want = [int]$c.Groups[2].Value
        Assert-True ($want -gt 0 -and $have -le $want) "Реплик больше, чем ожидается: $have / $want"
    }

    # Домен не из этого леса — понятная ошибка, а не пустой отчёт
    $msg = ''
    try { [void](Get-AdSnapshot -Server 'holding.local' -Cred @{} -Only 'nope.local' 3>$null) }
    catch { $msg = "$_" }
    Assert-True ($msg -like '*не найден в лесу*') "Неизвестный домен не дал ошибки: $msg"
}

Invoke-Check 'Холдинг: участники групп' `
{
    $members = @(($Big.Priv | Where-Object { $_.Domain -eq 'HOLDING' -and $_.Group -eq 'Domain Admins' }).Members)
    $expected =
        'HOLDING\Administrator',
        'HOLDING\svc.legacy · основная группа',
        'HOLDING\adm.old · отключена',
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

    # Отключённая учётка не входит в число участников, а в списке идёт последней и бледной
    $card = New-PrivCard $Big
    $row = [regex]::Match($card, '<summary><span class="nm" title="Domain Admins">.*?</details>').Value
    $first = [regex]::Match($row, '</span><span[^>]*>(\d+)</span>').Groups[1].Value
    Assert-True ($first -eq ($expected.Count - 1)) "Domain Admins HOLDING: в числе $first, ожидалось без отключённой учётки"
    Assert-True ($row -match '<span class="chip off">HOLDING\\adm\.old &#183; отключена<') 'Отключённая учётка не бледная'
    Assert-True ($row -notmatch 'chip off.*<span class="chip">') 'Отключённые учётки не в конце списка'
}

Invoke-Check 'Холдинг: выбор домена' `
{
    $server = 'holding.local'
    $scope = Select-ScanScope -Server $server -Cred @{} -Domain 'eu.holding.local' 3>$null
    Assert-True ("$($scope.Domains)" -eq 'eu.holding.local') "-Domain eu.holding.local: $($scope.Domains)"

    $scope = Select-ScanScope -Server $server -Cred @{} -Domain '*'
    Assert-True (-not @($scope.Domains).Count) '-Domain * должен выбрать весь лес'

    # В меню номер домена доверенного леса берётся из того же списка, что видит пользователь
    $choices = @(Get-ScanChoice -Server $server -Cred @{} 3>$null)
    $index = [array]::IndexOf(@($choices | ForEach-Object -MemberName Title), 'kz.partner.com')
    Assert-True ($index -gt 0) 'В меню нет домена доверенного леса'
    $Answers.Enqueue('x')
    $Answers.Enqueue("$index")
    $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
    Assert-True ($scope.Server -eq 'kz.partner.com') "Выбран не тот пункт: $($scope.Server)"

    # У доверенного леса из двух доменов свой пункт «Все домены леса»: весь лес с его сервера
    $index = [array]::IndexOf(@($choices | ForEach-Object { '{0}/{1}' -f $_.Group, $_.Title }), 'Доверенный лес partner.com/Все домены леса (2)')
    Assert-True ($index -gt 0) 'У доверенного леса partner.com нет пункта «Все домены леса»'
    $Answers.Enqueue("$index")
    $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
    $ok = $scope.Server -eq 'partner.com' -and -not @($scope.Domains).Count -and $scope.Title -eq 'все домены леса partner.com'
    Assert-True $ok "Весь доверенный лес выбран неверно: $($scope.Title) · $($scope.Server) · $($scope.Domains)"
}

Invoke-Check 'Холдинг: меню стрелками' `
{
    $server = 'holding.local'
    $choices = @(Get-ScanChoice -Server $server -Cred @{} 3>$null)
    $index = [array]::IndexOf(@($choices | ForEach-Object -MemberName Title), 'kz.partner.com')
    $script:MenuKeys = $true
    try
    {
        # Вниз до домена доверенного леса, лишняя стрелка вверх и обратно, Enter
        foreach ($k in (@('DownArrow') * $index) + 'UpArrow', 'DownArrow', 'Enter')
        {
            $MenuQueue.Enqueue($k)
        }
        $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True ($scope.Server -eq 'kz.partner.com') "Стрелками выбран не тот пункт: $($scope.Server)"

        # Стрелка вверх с первого пункта ведёт на последний — «Выход»; над ним последний домен
        $MenuQueue.Enqueue('UpArrow')
        $MenuQueue.Enqueue('Enter')
        $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True ($null -eq $scope) "Вверх с первого пункта должен быть «Выход»"
        foreach ($k in 'UpArrow', 'UpArrow', 'Enter')
        {
            $MenuQueue.Enqueue($k)
        }
        $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True ($scope.Title -eq $choices[-1].Title) "Над «Выходом» не последний пункт: $($scope.Title)"

        # Повторный выбор: курсор на следующем пункте, готовый пункт отмечен, меню на своём экране с верхнего угла
        $MenuQueue.Enqueue('Enter')
        $out = @(Select-ScanScope -Server $server -Cred @{} -Choices $choices -Start 2 -Done @{ 1='10:15' } -Status 'Последний отчёт: x' 3>$null 6>&1)
        $scope = @($out | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] })[0]
        $frame = ($out | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { "$($_.MessageData)" }) -join ''
        Assert-True ($scope.Index -eq 2) "Курсор не на следующем пункте: $($scope.Index)"
        Assert-True ($frame -match '✓ отчёт 10:15') 'Готовый пункт не отмечен'
        Assert-True ($frame -match 'Последний отчёт: x') 'Нет строки о последнем отчёте'
        Assert-True ($frame.Contains("$([char]27)[?1049h") -and $frame.Contains("$([char]27)[H")) 'Меню рисуется не на отдельном экране с верхнего угла'
        Assert-True ($frame -notmatch "$([char]27)\[\d+F") 'Меню перерисовывается сдвигом курсора вверх'
        $MenuQueue.Enqueue('Enter')
        $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
        Assert-True (-not @($scope.Domains).Count) 'Первый пункт должен выбрать весь лес'

        # Esc — выход без сбора
        $MenuQueue.Enqueue('Escape')
        $scope = Select-ScanScope -Server $server -Cred @{} -Domain '' 3>$null 6>$null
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

    # Пароль krbtgt в модели не меняли 200 дней; у лесного доверия с audit.example разрешена SID History
    Assert-True ($html -match 'Пароль krbtgt не меняли дольше') 'Нет замечания о старом пароле krbtgt'
    Assert-True ($html -match 'Лесные доверия с разрешённой SID History') 'Нет замечания об ослабленной SID-фильтрации'
    $partnerRow = [regex]::Match($html, '<tr><td>holding\.local</td><td><b>partner\.com</b>.*?</tr>').Value
    Assert-True ($partnerRow -match '<td>включена</td></tr>$') "У лесного доверия с partner.com SID-фильтрация не «включена»: $partnerRow"
    Assert-True (([regex]::Matches($html, 'class="h">DC01</text>')).Count -eq 2) 'На схеме репликации должно быть два разных DC01'

    # Схемы: у каждой своя легенда, увеличенный вид с кнопкой закрытия и подсказкой
    $svgCount = ([regex]::Matches($html, '<figure class="dia card">')).Count
    $legendCount = ([regex]::Matches($html, '<ul class="lgd">')).Count
    Assert-True ($svgCount -eq 5) "Ожидалось 5 схем: $svgCount"
    Assert-True ($legendCount -eq $svgCount) "Легенд $legendCount на $svgCount схем"
    Assert-True ($html -match '<button class="close"') 'Нет кнопки закрытия увеличенной схемы'
    Assert-True ($html -match '</div><ul class="hint">') 'Подсказка управления не под обозначениями'
    Assert-True ($html -match '<button class="lgh"') 'Обозначения нельзя свернуть'

    # Длинное имя CA переносится на вторую строку заголовка; таблицы CA и Exchange не повторяют схемы
    $caSvg = [string](New-CaSvg $Big)
    Assert-True ($caSvg -match 'class="h">Holding Enterprise Issuing</text><text[^>]*class="h">Certification Authority 2</text>') 'Длинное имя CA не перенесено'
    Assert-True ($caSvg -match 'Шаблоны: ') 'В подсказке CA нет списка шаблонов'

    # Заглавные буквы шире строчных, а имя через дефисы переносится после дефиса
    foreach ($name in 'CONTOSO ENTERPRISE ISSUING CA1', 'CORP-ENTERPRISE-ISSUING-CERTIFICATION-AUTHORITY')
    {
        $parts = @(Split-SvgText $name 30)
        $wide = @($parts | Where-Object { (Get-TextUnits $_) -gt 30 })
        Assert-True ($parts.Count -eq 2 -and -not $wide.Count) "Имя CA не уложено в две строки: $($parts -join ' | ')"
    }
    Assert-True ((@(Split-SvgText 'CORP-ROOT-CA-SERVER-01-PRIMARY' 30))[0] -like '*-') 'Перенос не после дефиса'
    Assert-True ($html -notmatch '<b>Центры сертификации</b>|Exchange · Holding</b>') 'Таблицы CA и Exchange дублируют схемы'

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

    # Кнопки дерева OU не трогают карточки ОС и групп, у которых тоже класс ou
    Assert-True ($html -match 'data-for="\.ou\.tree"' -and $html -match '<div class="ou tree">') 'У дерева OU нет своего класса для кнопок'

    # Плитки «Коротко»: в разметке их число, чтобы раскладка делила их на ровные ряды
    $tileCount = ([regex]::Matches($html, 'class="card kpi')).Count
    Assert-True ($html -match ('<div class="grid kpis" style="--n:{0};' -f $tileCount)) "Число плиток в разметке не совпадает с $tileCount"

    # Плитка ведёт только к разделу, который есть в отчёте
    $targets = @([regex]::Matches($html, 'class="card kpi[^"]*" href="#(\w+)"') | ForEach-Object { $_.Groups[1].Value })
    $lost = @($targets | Where-Object { $html -notmatch ('<h2 id="{0}">' -f $_) })
    Assert-True (-not $lost.Count) "Плитки ведут на несуществующие разделы: $($lost -join ', ')"

    # Всё, что сворачивается, по умолчанию свёрнуто
    Assert-True ($html -notmatch '<details[^>]*open') 'Есть блоки, раскрытые по умолчанию'

    # Тема: светлая по умолчанию, тёмная только переключателем
    Assert-True ($html -match '<input type="checkbox" id="dark">') 'Нет переключателя тёмной темы'
    Assert-True (-not ($html -match 'prefers-color-scheme')) 'Тёмная тема не должна включаться сама'

    # Списки ОС и групп видны сразу, без общего разворота; раскрываются только отдельные строки
    Assert-True ($html -match 'class="card osc"><div class="head">.*?</div><div class="note">Всего ОС: [^<]*</div><div class="ou os">') 'Список ОС спрятан или без сводки'
    Assert-True ($html -match 'class="card privc"><div class="head">.*?</div><div class="note">Групп: [^<]*</div><div class="ou priv"') 'Таблица групп спрятана или без сводки'
    Save-TestReport 'holding' $Big $html
}

Invoke-Check 'Холдинг: сайты без соединений между DC' `
{
    # Ветка дерева сайтов без единого соединения между их DC: в строгом режиме подсказка падала на .Count
    $siteOf = @{}
    foreach ($dc in $Big.DCs) { $siteOf[$dc.Name] = $dc.Site }
    $snap = $Big.PSObject.Copy()
    $snap.Conns = @($Big.Conns | Where-Object { $siteOf[$_.From] -eq $siteOf[$_.To] })
    $html = New-SummaryHtml $snap
    Assert-True ($html -match 'нет соединений между DC этих сайтов') 'Нет подсказки о сайтах без соединений'
}

Invoke-Check 'LDAP: значения атрибутов' `
{
    # Значения приходят коллекцией DirectorySearcher; её конструктор внутренний, поэтому она создаётся рефлексией
    $newValues =
    {
        param([object[]]$Values)
        $flags = [System.Reflection.BindingFlags]'NonPublic,Instance'
        $type = [System.DirectoryServices.ResultPropertyValueCollection]

        # Запятая не даёт конвейеру развернуть коллекцию в её элементы
        , [System.Activator]::CreateInstance($type, $flags, $null, @(, $Values), $null)
    }

    # Один двоичный атрибут (SID, сертификат) остаётся массивом байт, а не списком чисел
    $item = [ordered]@{}
    $bytes = [byte[]](1, 5, 0, 0)
    Set-LdapValue $item 'objectSid' (& $newValues @(, $bytes))
    Assert-True ($item.objectSid -is [byte[]] -and $item.objectSid.Length -eq 4) "Массив байт развернулся: $($item.objectSid.GetType().Name)"
    Set-LdapValue $item 'cACertificate' (& $newValues @($bytes, $bytes))
    Assert-True (@($item.cACertificate).Count -eq 2 -and $item.cACertificate[0] -is [byte[]]) 'Два сертификата не остались двумя массивами байт'
    Set-LdapValue $item 'member' (& $newValues @())
    Assert-True ($null -eq $item.member) 'Пустой атрибут должен быть $null'

    # Привилегированные группы читаются все, в том числе пустые
    Set-StubForest Small
    $snap = Get-AdSnapshot -Server 'alpha.local' -Cred @{}
    $bad = @($snap.Priv | Where-Object { $_.Count -lt 0 } | ForEach-Object -MemberName Group)
    Assert-True (-not $bad.Count) "Группы не прочитаны: $($bad -join ', ')"
    $empty = @($snap.Priv | Where-Object { $_.Group -eq 'Server Operators' })
    Assert-True ($empty.Count -eq 1 -and $empty[0].Count -eq 0) 'Пустая группа Server Operators должна быть с нулём участников'
}

Invoke-Check 'LDAP: группа больше 1500 участников' `
{
    # Результат поиска собирается из настоящих коллекций DirectorySearcher; конструкторы у них внутренние
    $flags = [System.Reflection.BindingFlags]'NonPublic,Instance'
    $valueType = [System.DirectoryServices.ResultPropertyValueCollection]
    $props = [System.Activator]::CreateInstance([System.DirectoryServices.ResultPropertyCollection], $flags, $null, @(), $null)
    $add = [System.DirectoryServices.ResultPropertyCollection].GetMethod('Add', $flags)
    $groupDn = 'CN=Big,OU=Groups,DC=alpha,DC=local'
    $first = [object[]]@(0..1499 | ForEach-Object { "CN=u$_,DC=alpha,DC=local" })
    [void]$add.Invoke($props, @('distinguishedname', [System.Activator]::CreateInstance($valueType, $flags, $null, @(, [object[]]@($groupDn)), $null)))
    [void]$add.Invoke($props, @('member;range=0-1499', [System.Activator]::CreateInstance($valueType, $flags, $null, @(, $first), $null)))

    # Остальные порции: 1500–2999 и последняя 3000–3499 с концом *
    $script:RangeAsked = [System.Collections.Generic.List[string]]::new()
    function Get-LdapRangePart
    {
        param([string]$Server, [hashtable]$Cred, [string]$Dn, [string]$Attr)
        $RangeAsked.Add($Attr)
        $from = [int]($Attr -replace '^.*=(\d+)-\*$', '$1')
        $to = [math]::Min($from + 1499, 3499)
        $key = if ($to -eq 3499) { "member;range=$from-*" } else { "member;range=$from-$to" }
        [pscustomobject]@{ Key=$key; Values=@($from..$to | ForEach-Object { "CN=u$_,DC=alpha,DC=local" }) }
    }
    $item = ConvertFrom-LdapResult $props @('member') 'alpha.local' @{}
    Assert-True ($item.Dn -eq $groupDn) "DN группы потерян: $($item.Dn)"
    Assert-True (@($item.member).Count -eq 3500) "Участников прочитано: $(@($item.member).Count) из 3500"
    Assert-True (@($item.member | Select-Object -Unique).Count -eq 3500) 'Порции участников повторяются'
    Assert-True (($RangeAsked -join ',') -eq 'member;range=1500-*,member;range=3000-*') "Порции запрошены неверно: $($RangeAsked -join ',')"
}

Invoke-Check 'LDAP: запасной порт 636' `
{
    # Порт 389 закрыт, 636 открыт: путь идёт на 636 с TLS. Объект DirectoryEntry при создании к серверу не подключается
    function Test-TcpPort
    {
        param([string]$Server, [int]$Port)
        $Server -eq 'both.local' -or ($Server -eq 'ssl.local' -and $Port -eq 636)
    }
    $ssl = [System.DirectoryServices.AuthenticationTypes]::SecureSocketsLayer
    $entry = New-LdapEntry 'LDAP://ssl.local/DC=ssl,DC=local' @{}
    Assert-True ($entry.psbase.Path -eq 'LDAP://ssl.local:636/DC=ssl,DC=local') "Путь при закрытом 389: $($entry.psbase.Path)"
    $sealing = [System.DirectoryServices.AuthenticationTypes]::Sealing
    Assert-True ($entry.psbase.AuthenticationType -band $ssl) 'При закрытом 389 нет TLS'
    Assert-True (-not ($entry.psbase.AuthenticationType -band $sealing)) 'Шифрование поверх TLS DC отклонит'
    $entry = New-LdapEntry 'LDAP://both.local/RootDSE' @{}
    Assert-True ($entry.psbase.Path -eq 'LDAP://both.local/RootDSE' -and -not ($entry.psbase.AuthenticationType -band $ssl)) "Путь при открытом 389: $($entry.psbase.Path)"
    Assert-True ($entry.psbase.AuthenticationType -band $sealing) 'На 389 нет подписи и шифрования'
    # Имя домена заменяется на отвечающий DC из DNS: к имени домена ADSI вне домена не пускает с учётными данными
    function Find-DcByDns
    {
        param([string]$Domain)
        if ($Domain -eq 'dom.local') { 'none.local', 'both.local' }
    }
    $entry = New-LdapEntry 'LDAP://dom.local/DC=dom,DC=local' @{}
    Assert-True ($entry.psbase.Path -eq 'LDAP://both.local/DC=dom,DC=local') "Имя домена не заменено на DC: $($entry.psbase.Path)"
    Assert-True ((Get-LdapPort 'none.local') -eq 0) 'Закрытый сервер считается доступным'
}

Invoke-Check 'Доступ: учётные данные только при отказе' `
{
    $script:Asked = 0
    $script:Typed = 'bad', 'good'
    function Read-AdCredential
    {
        param([string]$Server)
        $pass = $script:Typed[$script:Asked]
        $script:Asked++
        [pscredential]::new('ALPHA\u', (ConvertTo-SecureString -String $pass -AsPlainText -Force))
    }
    function Test-AdPassword
    {
        param([string]$Server, [pscredential]$Credential)
        $Credential.GetNetworkCredential().Password -eq 'good'
    }

    # Данные пришли — без вопросов, учётные данные те же
    $cred = Request-AdAccess 'holding.local' @{} 3>$null 6>$null
    Assert-True ($null -ne $cred -and -not $cred.Count -and $Asked -eq 0) "Спросил при доступе: $Asked"

    # Без доступа: неверный пароль — сообщение и новый вопрос, верный — данные и запоминание
    function Test-AdAccess
    {
        param([string]$Server, [hashtable]$Cred)
        if (-not $Cred.Count) { throw 'The user name or password is incorrect.' }
    }
    $out = @(Request-AdAccess 'holding.local' @{} 3>$null 6>&1)
    $cred = @($out | Where-Object { $_ -is [hashtable] })[0]
    $text = ($out | Where-Object { $_ -isnot [hashtable] } | ForEach-Object { "$_" }) -join ' | '
    Assert-True ($Asked -eq 2 -and $cred.Credential.GetNetworkCredential().Password -eq 'good') "Вопросов: $Asked"
    Assert-True ($text -match 'Неверный логин или пароль') "Нет сообщения о неверном пароле: $text"

    # Другой лес: введённые учётные данные пробуются раньше вопроса
    $cred = Request-AdAccess 'other.local' @{} 3>$null 6>$null
    Assert-True ($Asked -eq 2 -and $cred.Count) "Спросил снова при запомненных данных: $Asked"
}

Invoke-Check 'Отчёт: карточки учёток без списков' `
{
    # Все учётки активны: вместо пустой карточки с кнопками — пояснение
    $snap =
    [pscustomobject]@{
        Users = [pscustomobject]@{ Active=10; Stale=0; Disabled=0 }
        Comps = [pscustomobject]@{ Active=24; Stale=0; Disabled=0 }
        Lists = [pscustomobject]@{ UsersStale=@(); UsersDisabled=@(); UsersNoExpire=@(); CompsStale=@(); CompsDisabled=@() }
    }
    $html = New-AccountCards $snap
    Assert-True ($html -match 'Неактивных и отключённых нет') 'Нет пояснения в пустой карточке компьютеров'
    Assert-True ($html -match 'с неистекающим паролем нет') 'Нет пояснения в пустой карточке пользователей'
    Assert-True ($html -notmatch 'развернуть всё') 'Кнопки «развернуть всё» в карточке без списков'
}

#endregion Проверки

#region Main

$Failed = @($Results | Where-Object { -not $_.Ok })
$Color = if ($Failed.Count) { 'Red' } else { 'Green' }
Write-Host -Object ('Проверок: {0}, не прошло: {1}. Отчёты: {2}' -f $Results.Count, $Failed.Count, $OutPath) -ForegroundColor $Color
if ($Failed.Count) { exit 1 }

#endregion Main
