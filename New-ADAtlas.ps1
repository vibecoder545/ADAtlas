<#
    .SYNOPSIS
        ADAtlas — атлас леса Active Directory: схемы, опись и замечания одной HTML-страницей
    .DESCRIPTION
        Только читает AD через модуль ActiveDirectory (RSAT), ничего не устанавливает и не меняет.
        Собирает домены, доверия, сайты, подсети, репликацию, OU, учётные записи, GPO, PKI, Exchange, SCCM и DHCP
        и строит одну страницу со схемами и списком замечаний. Исходные данные сохраняются рядом в data.json.

        Перед сбором скрипт показывает домены леса и доверенных лесов и предлагает выбрать, что сканировать.

        -Target      контроллер домена, с которого читается лес; по умолчанию PDC текущего домена
        -Domain      что сканировать без вопроса: имя домена (FQDN) или * для всех доменов леса
        -Credential  учётная запись для чтения AD, если текущей не хватает прав
        -OutDir      папка для отчётов; по умолчанию Reports рядом со скриптом
    .NOTES
    ===========================================================================
        Название:       New-ADAtlas.ps1
        Автор:          Vibe Coder
        Организация:
        Изменен:        10.12.2026
        Версия:         1.4.0
    ===========================================================================
#>

#Requires -Version 5.1

param(
    [string]$Target,
    [string]$Domain,
    [pscredential]$Credential,
    [string]$OutDir = (Join-Path -Path $PSScriptRoot -ChildPath 'Reports')
)

Set-StrictMode -Version Latest

#region Конфигурация

$ErrorActionPreference = 'Stop'

# Пороги в днях: учётка без входа считается неактивной, сертификат CA — истекающим, пароль krbtgt — старым
$StaleDays  = 90
$CaDays     = 180
$KrbtgtDays = 180

# Сколько значений показывать в раскрывающемся списке; полный список остаётся в data.json
$ListLimit = 1000

# Счётчик карточек-таблиц: у каждой со сворачиваемыми строками свой класс для кнопок «развернуть всё»
$CardSeq = 0

# Привилегированные группы в порядке показа
$PrivOrder =
    'Enterprise Admins', 'Schema Admins', 'Domain Admins', 'Administrators',
    'Account Operators', 'Server Operators', 'Backup Operators', 'Print Operators'

# За сколько дней до конца поддержки ОС помечается как «поддержка до …»
$OsSoonDays = 180

# Конец расширенной поддержки: шаблон названия ОС и дата. Берётся первая подходящая строка; пустая дата — срок
# не известен. У Windows 10 и 11 и у Windows Server без года в названии выпуск по номеру сборки (см. $OsRelease):
# LTSC 2019 и 2021 в AD называются одинаково, а серверы полугодового канала — просто Windows Server
# Даты Windows 11 — для Enterprise и Education, у Pro и Home поддержка короче
$OsEnd =
    @('Server (2000|2003|2008)', '2020-01-14'),
    @('Server 2012', '2023-10-10'),
    @('Server 2016', '2027-01-12'),
    @('Server 2019', '2029-01-09'),
    @('Server 2022', '2031-10-14'),
    @('Server 2025', '2034-11-14'),
    @('^Windows Server (1709|1803|1809|1903|1909|2004|20H2)$', '2022-08-09'),
    @('^Windows Server 23H2$', '2025-10-24'),
    @('^Windows (2000|XP|Vista|7|8)\b', '2023-01-10'),
    @('^Windows 10 IoT .*LTS.* 1809$', '2029-01-09'),
    @('^Windows 10 IoT .*LTS.* 21H2$', '2032-01-13'),
    @('^Windows 10 .*LTS.* 1507$', '2025-10-14'),
    @('^Windows 10 .*LTS.* 1607$', '2026-10-13'),
    @('^Windows 10 .*LTS.* 1809$', '2029-01-09'),
    @('^Windows 10 .*LTS.* 21H2$', '2027-01-12'),
    @('^Windows 10 .*LTS', ''),
    @('^Windows 10\b', '2025-10-14'),
    @('^Windows 11 21H2$', '2024-10-08'),
    @('^Windows 11 22H2$', '2025-10-14'),
    @('^Windows 11 IoT .*LTS', '2034-10-10'),
    @('^Windows 11 .*LTS', '2029-10-09'),
    @('^Windows 11 23H2$', '2026-11-10'),
    @('^Windows 11 24H2$', '2027-10-12'),
    @('^Windows 11 25H2$', '2028-10-10')

# Когда даты $OsEnd последний раз сверяли с жизненным циклом Microsoft: через год в шапке отчёта предупреждение
$OsChecked = '2026-12-10'

# Выпуски Windows 10, 11 и Windows Server без года по номеру сборки: в названии ОС из AD их нет
$OsRelease =
@{
    10240 = '1507'
    10586 = '1511'
    14393 = '1607'
    15063 = '1703'
    16299 = '1709'
    17134 = '1803'
    17763 = '1809'
    18362 = '1903'
    18363 = '1909'
    19041 = '2004'
    19042 = '20H2'
    19043 = '21H1'
    19044 = '21H2'
    19045 = '22H2'
    22000 = '21H2'
    22621 = '22H2'
    22631 = '23H2'
    25398 = '23H2'
    26100 = '24H2'
    26200 = '25H2'
}

# Версия схемы (objectVersion) и выпуск Windows Server
$SchemaOs =
@{
    30 = '2003'
    31 = '2003 R2'
    44 = '2008'
    47 = '2008 R2'
    56 = '2012'
    69 = '2012 R2'
    87 = '2016'
    88 = '2019/2022'
    91 = '2025'
}

#endregion Конфигурация

#region Функции

# Функция кодирует текст для вставки в HTML
function Protect-Html
{
    param($Text)
    [System.Net.WebUtility]::HtmlEncode("$Text")
}

# Функция обрезает строку до заданной длины с многоточием
function Get-Short
{
    param($Text, [int]$Max)
    $str = "$Text"
    if ($str.Length -le $Max) { $str } else { '{0}…' -f $str.Substring(0, $Max - 1) }
}

# Функция форматирует число с разделителями разрядов
function Format-Num
{
    param($Value)
    '{0:N0}' -f $Value
}

# Функция возвращает значение компонента DN по номеру, без экранирования: Smith\, John -> Smith, John
function Get-Rdn
{
    param([string]$Dn, [int]$Index)
    $parts = @($Dn -split '(?<!\\),')
    if ($Index -lt $parts.Count) { $parts[$Index] -replace '^\w+=' -replace '\\(.)', '$1' }
}

# Функция возвращает DN родительского объекта
function Get-Parent
{
    param([string]$Dn)
    $Dn -replace '^.+?(?<!\\),'
}

# Функция возвращает CN из DN или исходную строку
function Get-CnName
{
    param([string]$Dn)
    if ($Dn -match 'CN=([^,]+)') { $Matches[1] } else { $Dn }
}

# Функция возвращает DNS-имя DC по DN объекта NTDS Settings или сервера; если сервера нет в карте — короткое имя
function Get-ServerHost
{
    param([string]$Dn, [hashtable]$Map)
    # From приходит как CN=NTDS Settings,CN=DC01,..., а To как CN=DC01,CN=Servers,...
    $srvDn = $Dn -replace '^CN=NTDS Settings,'
    $key = $srvDn.ToLower()
    if ($Map.ContainsKey($key)) { return $Map[$key] }
    (Get-Rdn $srvDn 0).ToLower()
}

# Функция переводит DN в путь OU вида Офис/Отдел
function ConvertTo-OuPath
{
    param([string]$Dn)
    $ous = @($Dn -split '(?<!\\),' | Where-Object { $_ -like 'OU=*' } | ForEach-Object { $_ -replace '^OU=' -replace '\\(.)', '$1' })
    [array]::Reverse($ous)
    $ous -join '/'
}

# Функция приводит название ОС к короткому виду без редакции
function ConvertTo-OsName
{
    param([string]$Os, [string]$Version)
    $editions   = 'Standard|Datacenter|Enterprise|Pro|Professional|Education|Evaluation|Essentials|Home|Business|Ultimate'
    $editionsRu = 'Корпоративная|Профессиональная|Домашняя|Для образовательных учреждений|Стандартная|Ознакомительная'

    $name = $Os -replace '^Microsoft\s+|[®™]'
    $name = $name -replace ('\s+({0})\b' -f $editions)
    $name = $name -replace ('\s+({0})' -f $editionsRu)

    # Adcli и realmd на Linux пишут 'unknown', если ОС не определилась
    if (-not $name -or $name -eq 'unknown') { return 'Не указана' }
    $name = $name.Trim()

    # OperatingSystemVersion выглядит как 10.0 (19045): по сборке виден выпуск Windows 10, 11
    # и сервера полугодового канала, у которого в названии нет года
    $byBuild = $name -match '^Windows 1[01]\b' -or $name -eq 'Windows Server'
    if ($byBuild -and $Version -match '\((\d+)\)' -and $OsRelease.ContainsKey([int]$Matches[1]))
    {
        $name = '{0} {1}' -f $name, $OsRelease[[int]$Matches[1]]
    }
    $name
}

# Функция возвращает дату конца поддержки ОС или $null, если срок не известен
function Get-OsEnd
{
    param([string]$Os)
    foreach ($row in $OsEnd)
    {
        if ($Os -notmatch $row[0]) { continue }
        if ($row[1]) { return [datetime]$row[1] }
        return
    }
}

# Функция проверяет, что поддержка ОС уже закончилась
function Test-OldOs
{
    param([string]$Os)
    $end = Get-OsEnd $Os
    [bool]($end -and $end -lt (Get-Date))
}

# Функция возвращает метку «поддержка до …», если до конца поддержки ОС осталось меньше $OsSoonDays
function Get-OsSoonTag
{
    param([string]$Os)
    $end = Get-OsEnd $Os
    if (-not $end -or $end -lt (Get-Date) -or $end -gt (Get-Date).AddDays($OsSoonDays)) { return '' }
    ' <span class="tag warn">поддержка до {0}</span>' -f $end.ToString('dd.MM.yyyy')
}

# Функция переводит serialNumber сервера Exchange в название и номер сборки
function ConvertTo-ExVersion
{
    param([string]$Serial)
    if ($Serial -notmatch 'Version (\d+)\.(\d+) \(Build (\d+)\.(\d+)')
    {
        if ($Serial) { return "версия не определена: $Serial" }
        return 'версия не определена'
    }
    $major = [int]$Matches[1]
    $minor = [int]$Matches[2]
    $build = [int]$Matches[3]
    $rev   = $Matches[4]

    # В AD номер сборки Exchange 2013+ хранится с префиксом 3: 31748 = 1748
    if ($build -ge 30000) { $build -= 30000 }

    $name = 'Exchange {0}.{1}' -f $major, $minor
    if ($major -eq 14) { $name = 'Exchange 2010' }
    if ($major -eq 15) { $name = 'Exchange 2013' }
    if ($major -eq 15 -and $minor -eq 1) { $name = 'Exchange 2016' }
    if ($major -eq 15 -and $minor -eq 2) { $name = 'Exchange 2019' }
    if ($major -eq 15 -and $minor -eq 2 -and $build -ge 2562) { $name = 'Exchange SE' }
    '{0} · {1}.{2}.{3}.{4}' -f $name, $major, $minor, $build, $rev
}

# Функция проверяет, что версия Exchange известна и снята с поддержки: поддерживается только Exchange SE
function Test-OldExchange
{
    param([string]$Version)
    $Version -match '^Exchange ' -and $Version -notmatch '^Exchange SE'
}

# Функция переводит IPv4-адрес в число
function ConvertTo-IpNumber
{
    param([ipaddress]$Address)
    $bytes = $Address.GetAddressBytes()
    [array]::Reverse($bytes)
    [int64][System.BitConverter]::ToUInt32($bytes, 0)
}

# Функция проверяет, входит ли IPv4-адрес в подсеть вида 10.0.0.0/24
function Test-Subnet
{
    param([string]$Ip, [string]$Cidr)
    $net, $bits = $Cidr -split '/'
    $addr = $null
    $base = $null
    $len = 0
    if (-not [ipaddress]::TryParse($Ip, [ref]$addr) -or -not [ipaddress]::TryParse("$net", [ref]$base)) { return $false }
    if (-not [int]::TryParse("$bits", [ref]$len) -or $len -lt 0 -or $len -gt 32) { return $false }

    $v4 = [System.Net.Sockets.AddressFamily]::InterNetwork
    if ($addr.AddressFamily -ne $v4 -or $base.AddressFamily -ne $v4) { return $false }

    $mask = [int64]([math]::Pow(2, 32) - [math]::Pow(2, 32 - $len))
    ((ConvertTo-IpNumber $addr) -band $mask) -eq ((ConvertTo-IpNumber $base) -band $mask)
}

# Функция разбирает атрибут gPLink: GUID политики и признаки ссылки
function Get-GpLinkInfo
{
    param([string]$GpLink)
    # Число после «;»: бит 1 — ссылка отключена, бит 2 — принудительная
    $opt = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    foreach ($m in [regex]::Matches($GpLink, 'cn=(\{[0-9a-f-]+\})[^;\]]*;(\d+)', $opt))
    {
        $flags = [int]$m.Groups[2].Value
        [pscustomobject]@{ Guid=$m.Groups[1].Value.ToUpper(); Off=[bool]($flags -band 1); Forced=[bool]($flags -band 2) }
    }
}

# Функция переводит LastLogonTimestamp в дату для человека
function Format-LogonDate
{
    param($FileTime)
    if (-not $FileTime) { return 'входа не было' }
    [datetime]::FromFileTime([int64]$FileTime).ToString('dd.MM.yyyy')
}

# Функция считает ссылки на GPO в атрибуте gPLink
function Get-GpLinkCount
{
    param([string]$GpLink)
    $opt = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    [regex]::Matches($GpLink, 'LDAP://', $opt).Count
}

# Функция разбирает сертификат CA из объекта AD
function Get-CaInfo
{
    param($Entry, [string]$Kind)

    # После продления CA в атрибуте лежат и старые сертификаты, в любом порядке: берётся самый свежий
    $certs =
    foreach ($raw in @($Entry.cACertificate | Where-Object { $_ }))
    {
        [System.Security.Cryptography.X509Certificates.X509Certificate2]::new([byte[]]$raw)
    }
    $cert = @($certs | Sort-Object -Property NotAfter -Descending) | Select-Object -First 1
    if (-not $cert) { return }

    [pscustomobject] `
    @{
        Name      = $Entry.Name
        Host      = $Entry.dNSHostName
        Kind      = $Kind
        Subject   = $cert.Subject
        Issuer    = $cert.Issuer
        Thumb     = $cert.Thumbprint
        NotAfter  = $cert.NotAfter.ToString('dd.MM.yyyy')
        Days      = [int]($cert.NotAfter - (Get-Date)).TotalDays
        Templates = @($Entry.certificateTemplates | Where-Object { $_ }).Count
        TplNames  = @($Entry.certificateTemplates | Where-Object { $_ } | Sort-Object)
    }
}

# Функция суммирует числа; для пустого списка возвращает 0
function Get-Sum
{
    param([object[]]$Values)
    $sum = 0
    foreach ($v in $Values)
    {
        $sum += $v
    }
    $sum
}

# Функция возвращает доверия с доменами вне леса
function Get-ExternalTrust
{
    param($Snap)
    $names = @($Snap.Domains | ForEach-Object -MemberName Name)
    @($Snap.Trusts | Where-Object { -not $_.Intra -and $names -notcontains $_.To })
}

# Функция находит DC, чей IP не входит ни в одну подсеть его сайта
function Get-OffNetDc
{
    param($Snap)
    # Такой DC и его клиенты определят свой сайт неверно
    $result = @{}
    foreach ($dc in $Snap.DCs)
    {
        if (-not $dc.IP) { continue }
        $nets = @($Snap.Sites |
            Where-Object { $_.Name -eq $dc.Site } |
            ForEach-Object { $_.Subnets } |
            Where-Object { $_ -match '^\d+\.\d+\.\d+\.\d+/\d+$' })

        # Сайт без подсетей — отдельное замечание, второй раз о том же не говорим
        # IPv6-подсети для IPv4-адреса DC ничего не решают: сайт только с ними тоже пропускается
        if (-not $nets.Count) { continue }
        if (-not @($nets | Where-Object { Test-Subnet $dc.IP $_ }).Count) { $result[$dc.Name] = $true }
    }
    $result
}

# Функция возвращает DNS-имя домена по DN объекта: DC=eu,DC=corp,DC=local -> eu.corp.local
function Get-DnDomain
{
    param([string]$Dn)
    $parts = @($Dn -split '(?<!\\),' | Where-Object { $_ -like 'DC=*' } | ForEach-Object { $_.Substring(3) })
    $parts -join '.'
}

# Функция возвращает пометку « · отключена» для отключённой учётки: бит 2 в userAccountControl
function Get-DisabledMark
{
    param($Object)
    $uac = $Object.PSObject.Properties['userAccountControl']
    if ($uac -and ([int]$uac.Value -band 2)) { ' · отключена' } else { '' }
}

# Функция раскрывает участников группы по атрибуту member, без Get-ADGroupMember: он падает на участниках
# из других лесов. Вложенные группы обходятся, объекты других доменов леса читаются с их домена,
# ForeignSecurityPrincipals переводятся из SID в имя через доверие. Учётки, у которых группа основная
# (primaryGroupID), в атрибуте member не видны и ищутся отдельно. Отключённая учётка помечается « · отключена»
function Get-GroupMemberList
{
    param([string]$GroupDn, [hashtable]$Cred)
    $result = [System.Collections.Generic.List[string]]::new()
    $seen = @{}
    $queue = [System.Collections.Generic.Queue[object]]::new()
    $queue.Enqueue(@($GroupDn, ''))
    while ($queue.Count)
    {
        $next = $queue.Dequeue()
        $dn = $next[0]
        $via = if ($next[1]) { " · через $($next[1])" } else { '' }
        if ($seen.ContainsKey($dn)) { continue }
        $seen[$dn] = $true

        $domain = Get-DnDomain $dn

        # Корневую группу не прочитать — ошибка уходит наверх; вложенную — она остаётся строкой списка
        try
        {
            $group = Get-ADObject -Server $domain @Cred -Identity $dn -Properties member, objectSid
        }
        catch
        {
            if ($dn -eq $GroupDn) { throw }
            $result.Add(('{0} · группа не прочитана{1}' -f (Get-Rdn $dn), $via))
            continue
        }
        $sidText = "$($group.objectSid)"
        $primary = @()
        if ($sidText -like 'S-1-5-21-*')
        {
            $rid = $sidText -replace '^.+-'
            try
            {
                $props = 'msDS-PrincipalName', 'userAccountControl'
                $primary = @(Get-ADObject -Server $domain @Cred -LDAPFilter "(primaryGroupID=$rid)" -Properties $props)
            }
            catch
            {
                $result.Add(('{0} · основная группа: участники не прочитаны{1}' -f (Get-Rdn $dn), $via))
            }
        }
        foreach ($p in $primary)
        {
            $pDn = $p.DistinguishedName
            if ($seen.ContainsKey($pDn)) { continue }
            $seen[$pDn] = $true
            $pName = $p.'msDS-PrincipalName'
            if (-not $pName) { $pName = Get-Rdn $pDn }
            $result.Add(('{0}{1} · основная группа{2}' -f $pName, (Get-DisabledMark $p), $via))
        }
        foreach ($m in @($group.member))
        {
            if ($seen.ContainsKey($m)) { continue }
            if ($m -match ',CN=ForeignSecurityPrincipals,')
            {
                $seen[$m] = $true
                $sid = Get-Rdn $m
                $name = $sid
                try { $name = [System.Security.Principal.SecurityIdentifier]::new($sid).Translate([System.Security.Principal.NTAccount]).Value }
                catch { }
                # Не доменный SID (S-1-5-11 и подобные) — встроенный субъект Windows, а не учётка другого леса
                $kind = if ($sid -like 'S-1-5-21-*') { 'другой лес' } else { 'встроенный субъект' }
                $result.Add(('{0} · {1}{2}' -f $name, $kind, $via))
                continue
            }
            try
            {
                $props = 'objectClass', 'msDS-PrincipalName', 'userAccountControl'
                $obj = Get-ADObject -Server (Get-DnDomain $m) @Cred -Identity $m -Properties $props
            }
            catch
            {
                $seen[$m] = $true
                $result.Add(('{0} · не прочитан{1}' -f (Get-Rdn $m), $via))
                continue
            }
            $name = $obj.'msDS-PrincipalName'
            if (-not $name) { $name = Get-Rdn $m }
            if ($obj.objectClass -eq 'group')
            {
                $queue.Enqueue(@($m, $name))
                continue
            }
            $seen[$m] = $true
            $result.Add(('{0}{1}{2}' -f $name, (Get-DisabledMark $obj), $via))
        }
    }
    $result
}

#endregion Функции

#region Сбор данных

# Функция собирает снимок леса: домены, объекты, сайты, репликацию и сервисы
function Get-AdSnapshot
{
    param([hashtable]$Params, [hashtable]$Cred, [string[]]$Only)

    $cut      = (Get-Date).AddDays(-$StaleDays)
    $cutFt    = $cut.ToFileTime()
    $forest   = Get-ADForest @Params
    $rootDse  = Get-ADRootDSE @Params
    $cfgNc    = $rootDse.configurationNamingContext
    $schemaNc = $rootDse.schemaNamingContext

    # Списки имён за числами отчёта, чтобы по каждой цифре можно было посмотреть, кто это
    $lists = @{}
    foreach ($key in 'UsersStale', 'UsersDisabled', 'UsersNoExpire', 'CompsStale', 'CompsDisabled')
    {
        $lists[$key] = [System.Collections.Generic.List[string]]::new()
    }

    $snap =
    [pscustomobject] `
    @{
        Forest     = $forest.Name
        AllDomains = @($forest.Domains | Sort-Object)
        ForestMode = "$($forest.ForestMode)"
        Root       = $forest.RootDomain
        Schema     = $forest.SchemaMaster
        Naming     = $forest.DomainNamingMaster
        SchemaVer  = $null
        RecycleBin = $null
        Tombstone  = $null
        Users      = @{ Active=0; Stale=0; Disabled=0; NoExpire=0 }
        Comps      = @{ Active=0; Stale=0; Disabled=0 }
        Groups     = 0
        GPO        = 0
        OS         = @{}
        Domains    = [System.Collections.Generic.List[object]]::new()
        DCs        = [System.Collections.Generic.List[object]]::new()
        Trusts     = [System.Collections.Generic.List[object]]::new()
        Priv       = [System.Collections.Generic.List[object]]::new()
        Sites      = @()
        Subnets    = @()
        Links      = @()
        Conns      = @()
        Partitions = @()
        Fail       = @{}
        Skipped    = [System.Collections.Generic.List[string]]::new()
        Down       = [System.Collections.Generic.List[string]]::new()
        NoRepl     = [System.Collections.Generic.List[string]]::new()
        Ca         = @()
        Templates  = 0
        Exchange   = $null
        Sccm       = [System.Collections.Generic.List[object]]::new()
        Dhcp       = @()
        Lists      = $lists
        OsHosts    = @{}
    }

    try
    {
        $snap.SchemaVer = (Get-ADObject @Params -Identity $schemaNc -Properties objectVersion).objectVersion
    }
    catch { }
    try
    {
        $feature = Get-ADOptionalFeature @Params -Filter "Name -eq 'Recycle Bin Feature'"
        $snap.RecycleBin = @($feature.EnabledScopes).Count -gt 0
    }
    catch { }
    try
    {
        $dsDn = "CN=Directory Service,CN=Windows NT,CN=Services,$cfgNc"
        $snap.Tombstone = (Get-ADObject @Params -Identity $dsDn -Properties tombstoneLifetime).tombstoneLifetime
    }
    catch
    {
        # -1: прочитать не удалось; $null — атрибут не задан, и действует срок по умолчанию
        $snap.Tombstone = -1
    }

    # Где привязана каждая политика: сайты, корни доменов, OU. Что не встретилось ни разу, то GPO без ссылок
    $gpLinks = @{}
    $gpoBy = @{}
    $addLinks =
    {
        param([string]$GpLink, [string]$Target)
        foreach ($link in Get-GpLinkInfo $GpLink)
        {
            if (-not $gpLinks.ContainsKey($link.Guid)) { $gpLinks[$link.Guid] = [System.Collections.Generic.List[string]]::new() }
            $mark = ''
            if ($link.Forced) { $mark = ' · принудительно' }
            if ($link.Off) { $mark = ' · ссылка отключена' }
            $gpLinks[$link.Guid].Add("$Target$mark")
        }
    }
    $siteParams =
    @{
        SearchBase  = "CN=Sites,$cfgNc"
        SearchScope = 'OneLevel'
        Filter      = "objectClass -eq 'site'"
        Properties  = 'gPLink'
    }
    $siteObjs = @(Get-ADObject @Params @siteParams)

    # Серверы сайтов с NTDS Settings — все DC леса: по DN сервера находится DNS-имя DC
    # Короткие имена DC в разных доменах могут совпадать, поэтому дальше DC везде различаются по DNS-имени
    $srvMap = @{}
    $forestDcs = [System.Collections.Generic.List[object]]::new()
    $srvParams =
    @{
        SearchBase = "CN=Sites,$cfgNc"
        Filter     = "objectClass -eq 'server'"
        Properties = 'dNSHostName'
    }
    $ntdsParams =
    @{
        SearchBase = "CN=Sites,$cfgNc"
        Filter     = "objectClass -eq 'nTDSDSA'"
    }
    $servers = @{}
    foreach ($s in Get-ADObject @Params @srvParams)
    {
        $servers[$s.DistinguishedName.ToLower()] = $s
        if ($s.dNSHostName) { $srvMap[$s.DistinguishedName.ToLower()] = "$($s.dNSHostName)".ToLower() }
    }
    foreach ($ntds in Get-ADObject @Params @ntdsParams)
    {
        $srvDn = Get-Parent $ntds.DistinguishedName
        if (-not $servers.ContainsKey($srvDn.ToLower())) { continue }
        $item = [pscustomobject]@{ Short=(Get-Rdn $srvDn 0).ToUpper(); Site=(Get-Rdn $srvDn 2) }
        $forestDcs.Add($item)
    }
    foreach ($site in $siteObjs)
    {
        & $addLinks $site.gPLink "сайт $($site.Name)"
    }

    $doms = @($forest.Domains)
    if ($Only) { $doms = @($doms | Where-Object { $Only -contains $_ }) }
    if (-not $doms.Count)
    {
        $msg = 'Домен {0} не найден в лесу {1}. Домены леса: {2}'
        throw ($msg -f ($Only -join ', '), $forest.Name, (@($forest.Domains) -join ', '))
    }
    $i = 0
    foreach ($name in $doms)
    {
        Write-Progress -Activity 'ADAtlas: сбор данных' -Status "Домен $name" -PercentComplete (100 * $i / $doms.Count)
        $i++
        $srv = @{ Server=$name } + $Cred

        # Данные домена копятся отдельно и попадают в снимок только целиком: сбой на середине не оставит
        # в общих итогах половину домена, которого нет в таблице доменов
        $acc =
        [pscustomobject] `
        @{
            Users   = @{ Active=0; Stale=0; Disabled=0; NoExpire=0 }
            Comps   = @{ Active=0; Stale=0; Disabled=0 }
            Groups  = 0
            OS      = @{}
            OsHosts = @{}
            Lists   = @{}
            DCs     = [System.Collections.Generic.List[object]]::new()
            Trusts  = [System.Collections.Generic.List[object]]::new()
            Priv    = [System.Collections.Generic.List[object]]::new()
            Sccm    = [System.Collections.Generic.List[object]]::new()
            Links   = [System.Collections.Generic.List[object]]::new()
        }
        foreach ($key in $lists.Keys)
        {
            $acc.Lists[$key] = [System.Collections.Generic.List[string]]::new()
        }
        try
        {
            $adDomain = Get-ADDomain @srv
            $dn = $adDomain.DistinguishedName
            $root = Get-ADObject @srv -Identity $dn -Properties gPLink, 'ms-DS-MachineAccountQuota'
            $acc.Links.Add(@($root.gPLink, $adDomain.DNSRoot))
            $inUsers = [System.Collections.Generic.List[string]]::new()
            $inComps = [System.Collections.Generic.List[string]]::new()

            $domain =
            [pscustomobject] `
            @{
                Name     = $adDomain.DNSRoot
                NetBIOS  = $adDomain.NetBIOSName
                Dn       = $dn
                Mode     = "$($adDomain.DomainMode)"
                Parent   = $adDomain.ParentDomain
                PDC      = $adDomain.PDCEmulator
                RID      = $adDomain.RIDMaster
                Infra    = $adDomain.InfrastructureMaster
                Users    = 0
                Comps    = 0
                DCs      = 0
                Gpo      = 0
                RootGpo  = Get-GpLinkCount $root.gPLink
                Unlinked = @()
                Gpos     = @()
                Ous      = @()
                InUsers  = 0
                InComps  = 0
                InUNames = $inUsers
                InCNames = $inComps
                MinLen   = $null
                Lockout  = $null
                Krbtgt   = $null
                Maq      = $root.'ms-DS-MachineAccountQuota'
            }
            try
            {
                $policy = Get-ADDefaultDomainPasswordPolicy @srv
                $domain.MinLen = $policy.MinPasswordLength
                $domain.Lockout = $policy.LockoutThreshold
            }
            catch { }
            try
            {
                $krbtgt = Get-ADUser @srv -Identity krbtgt -Properties PasswordLastSet
                if ($krbtgt.PasswordLastSet) { $domain.Krbtgt = [int]((Get-Date) - $krbtgt.PasswordLastSet).TotalDays }
            }
            catch { }

            # Счётчики объектов по родительскому DN, из них потом строится дерево OU
            $uBy = @{}
            $cBy = @{}
            $gBy = @{}
            $cnUsers = "CN=Users,$dn"
            $cnComps = "CN=Computers,$dn"

            # Учётки междоменного доверия (вида Z$, флаг 2048) — служебные, это не пользователи
            $userFilter = '(!(userAccountControl:1.2.840.113556.1.4.803:=2048))'
            foreach ($u in Get-ADUser @srv -LDAPFilter $userFilter -Properties LastLogonTimestamp, PasswordNeverExpires, whenCreated)
            {
                $domain.Users++
                $par = Get-Parent $u.DistinguishedName
                $uBy[$par] = 1 + $uBy[$par]
                $login = '{0}\{1}' -f $adDomain.NetBIOSName, $u.SamAccountName
                if (-not $u.Enabled)
                {
                    $acc.Users.Disabled++
                    $acc.Lists.UsersDisabled.Add($login)
                    continue
                }

                # Новая учётка без входа ещё не «старая»
                $stale = $u.LastLogonTimestamp -lt $cutFt -and $u.whenCreated -lt $cut
                if ($stale)
                {
                    $acc.Users.Stale++
                    $acc.Lists.UsersStale.Add(('{0} ({1})' -f $login, (Format-LogonDate $u.LastLogonTimestamp)))
                }
                else
                {
                    $acc.Users.Active++
                }
                if ($u.PasswordNeverExpires)
                {
                    $acc.Users.NoExpire++
                    $acc.Lists.UsersNoExpire.Add($login)
                }

                # RID < 1000: встроенные Administrator, Guest, krbtgt и т. п.
                if ($par -eq $cnUsers -and [int]("$($u.SID)" -replace '^.+-') -ge 1000)
                {
                    $domain.InUsers++
                    $inUsers.Add($login)
                }
            }

            # Управляемые учётки служб (gMSA, MSA, dMSA) — наследники класса computer, но это не компьютеры
            $compFilter = '(&(!(objectClass=msDS-GroupManagedServiceAccount))(!(objectClass=msDS-ManagedServiceAccount))(!(objectClass=msDS-DelegatedManagedServiceAccount)))'
            $compProps = 'LastLogonTimestamp', 'OperatingSystem', 'OperatingSystemVersion', 'whenCreated'
            foreach ($c in Get-ADComputer @srv -LDAPFilter $compFilter -Properties $compProps)
            {
                $domain.Comps++
                $par = Get-Parent $c.DistinguishedName
                $cBy[$par] = 1 + $cBy[$par]
                $pcName = '{0}\{1}' -f $adDomain.NetBIOSName, $c.Name
                if (-not $c.Enabled)
                {
                    $acc.Comps.Disabled++
                    $acc.Lists.CompsDisabled.Add($pcName)
                    continue
                }

                $os = ConvertTo-OsName $c.OperatingSystem $c.OperatingSystemVersion
                $acc.OS[$os] = 1 + $acc.OS[$os]
                if (-not $acc.OsHosts.ContainsKey($os)) { $acc.OsHosts[$os] = [System.Collections.Generic.List[string]]::new() }
                $acc.OsHosts[$os].Add($pcName)

                $stale = $c.LastLogonTimestamp -lt $cutFt -and $c.whenCreated -lt $cut
                if ($stale)
                {
                    $acc.Comps.Stale++
                    $acc.Lists.CompsStale.Add(('{0} ({1})' -f $pcName, (Format-LogonDate $c.LastLogonTimestamp)))
                }
                else
                {
                    $acc.Comps.Active++
                }
                if ($par -eq $cnComps)
                {
                    $domain.InComps++
                    $inComps.Add($pcName)
                }
            }

            foreach ($g in Get-ADGroup @srv -Filter *)
            {
                $acc.Groups++
                $par = Get-Parent $g.DistinguishedName
                $gBy[$par] = 1 + $gBy[$par]
            }

            $gpoParams =
            @{
                SearchBase  = "CN=Policies,CN=System,$dn"
                SearchScope = 'OneLevel'
                Filter      = "objectClass -eq 'groupPolicyContainer'"
                Properties  = 'displayName', 'flags', 'versionNumber', 'whenChanged'
            }
            $gpos = @(Get-ADObject @srv @gpoParams)
            $domain.Gpo = $gpos.Count

            $ous =
            foreach ($o in Get-ADOrganizationalUnit @srv -Filter * -Properties gPLink, gPOptions)
            {
                $ouDn = $o.DistinguishedName
                $acc.Links.Add(@($o.gPLink, ('{0}/{1}' -f $adDomain.DNSRoot, (ConvertTo-OuPath $ouDn))))

                [pscustomobject] `
                @{
                    Dn     = $ouDn
                    Name   = $o.Name
                    Parent = Get-Parent $ouDn
                    U      = [int]$uBy[$ouDn]
                    C      = [int]$cBy[$ouDn]
                    G      = [int]$gBy[$ouDn]
                    Gpo    = Get-GpLinkCount $o.gPLink
                    Block  = ([int]$o.gPOptions -band 1) -eq 1
                }
            }
            $domain.Ous = @($ous)

            foreach ($dc in Get-ADDomainController @srv -Filter *)
            {
                $domain.DCs++
                $item =
                [pscustomobject] `
                @{
                    Name   = "$($dc.HostName)".ToLower()
                    Short  = $dc.Name.ToUpper()
                    Domain = $adDomain.DNSRoot
                    Site   = $dc.Site
                    OS     = ConvertTo-OsName $dc.OperatingSystem $dc.OperatingSystemVersion
                    IP     = $dc.IPv4Address
                    GC     = $dc.IsGlobalCatalog
                    RODC   = $dc.IsReadOnly
                }
                $acc.DCs.Add($item)
            }

            foreach ($t in Get-ADTrust @srv -Filter *)
            {
                $item =
                [pscustomobject] `
                @{
                    From       = $adDomain.DNSRoot
                    To         = $t.Target
                    Direction  = "$($t.Direction)"
                    Type       = "$($t.TrustType)"
                    Forest     = [bool]$t.ForestTransitive
                    Intra      = [bool]$t.IntraForest
                    Selective  = [bool]$t.SelectiveAuthentication
                    Quarantine = [bool]$t.SIDFilteringQuarantined
                    SidHistory = [bool]([int]$t.TrustAttributes -band 0x40)
                }
                $acc.Trusts.Add($item)
            }

            $sidBase = "$($adDomain.DomainSID)"
            $priv = [ordered]@{}
            $priv['S-1-5-32-544'] = 'Administrators'
            $priv["$sidBase-512"] = 'Domain Admins'
            if ($adDomain.DNSRoot -eq $forest.RootDomain)
            {
                $priv["$sidBase-519"] = 'Enterprise Admins'
                $priv["$sidBase-518"] = 'Schema Admins'
            }
            $priv['S-1-5-32-548'] = 'Account Operators'
            $priv['S-1-5-32-549'] = 'Server Operators'
            $priv['S-1-5-32-551'] = 'Backup Operators'
            $priv['S-1-5-32-550'] = 'Print Operators'

            foreach ($sid in $priv.Keys)
            {
                $count = -1
                $members = @()
                try
                {
                    $groupDn = (Get-ADGroup @srv -Identity $sid).DistinguishedName
                    $members = @(Get-GroupMemberList -GroupDn $groupDn -Cred $Cred | Sort-Object)
                    $count = $members.Count
                }
                catch { Write-Warning -Message "Группа $($priv[$sid]) в домене ${name}: участники не прочитаны" }
                $item = [pscustomobject]@{ Group=$priv[$sid]; Domain=$adDomain.NetBIOSName; Count=$count; Members=$members }
                $acc.Priv.Add($item)
            }

            # Контейнера System Management нет, если схема не расширена под SCCM: это не ошибка
            try
            {
                $mpParams =
                @{
                    SearchBase = "CN=System Management,CN=System,$dn"
                    Filter     = "objectClass -eq 'mSSMSManagementPoint' -and Name -like 'SMS-MP-*'"
                    Properties = 'mSSMSMPName', 'mSSMSSiteCode', 'mSSMSVersion'
                }
                foreach ($mp in Get-ADObject @srv @mpParams)
                {
                    $item =
                    [pscustomobject] `
                    @{
                        Domain  = $adDomain.DNSRoot
                        Code    = $mp.mSSMSSiteCode
                        Host    = @($mp.mSSMSMPName) -join ', '
                        Version = $mp.mSSMSVersion
                    }
                    $acc.Sccm.Add($item)
                }
            }
            catch { }

            foreach ($key in @($acc.Users.Keys)) { $snap.Users[$key] += $acc.Users[$key] }
            foreach ($key in @($acc.Comps.Keys)) { $snap.Comps[$key] += $acc.Comps[$key] }
            foreach ($key in $acc.Lists.Keys) { $lists[$key].AddRange($acc.Lists[$key]) }
            foreach ($os in $acc.OS.Keys)
            {
                $snap.OS[$os] = $acc.OS[$os] + $snap.OS[$os]
                if (-not $snap.OsHosts.ContainsKey($os)) { $snap.OsHosts[$os] = [System.Collections.Generic.List[string]]::new() }
                $snap.OsHosts[$os].AddRange($acc.OsHosts[$os])
            }
            foreach ($key in 'DCs', 'Trusts', 'Priv', 'Sccm') { $snap.$key.AddRange($acc.$key) }
            foreach ($link in $acc.Links) { & $addLinks $link[0] $link[1] }
            $snap.Groups += $acc.Groups
            $snap.GPO += $gpos.Count
            $gpoBy[$adDomain.DNSRoot] = $gpos
            $snap.Domains.Add($domain)
        }
        catch
        {
            Write-Warning -Message ('Домен {0}: {1}' -f $name, $_.Exception.Message)
            $snap.Skipped.Add(('{0}: {1}' -f $name, $_.Exception.Message))
        }
    }

    foreach ($domain in $snap.Domains)
    {
        $gpoList =
        foreach ($gpo in $gpoBy[$domain.Name])
        {
            $guid = "$($gpo.Name)".ToUpper()
            $links = @()
            if ($gpLinks.ContainsKey($guid)) { $links = @($gpLinks[$guid] | Sort-Object) }
            $gpoName = if ($gpo.displayName) { $gpo.displayName } else { $gpo.Name }
            $changed = if ($gpo.whenChanged) { $gpo.whenChanged.ToString('dd.MM.yyyy') } else { '' }

            # Status: 0 — включена, 1 — отключены параметры пользователя, 2 — компьютера, 3 — все
            [pscustomobject] `
            @{
                Name    = $gpoName
                Status  = [int]$gpo.flags
                Version = [int]$gpo.versionNumber
                Changed = $changed
                Links   = $links
            }
        }
        $domain.Gpos = @($gpoList | Sort-Object -Property Name)
        $domain.Unlinked = @($domain.Gpos | Where-Object { -not $_.Links.Count } | ForEach-Object -MemberName Name)
    }

    Write-Progress -Activity 'ADAtlas: сбор данных' -Status 'Сайты, подсети, репликация' -PercentComplete 90
    $subnets =
    foreach ($net in Get-ADReplicationSubnet @Params -Filter *)
    {
        $siteName = if ($net.Site) { Get-Rdn $net.Site 0 } else { '' }
        [pscustomobject]@{ Name=$net.Name; Site=$siteName }
    }
    $snap.Subnets = @($subnets)

    $sites =
    foreach ($site in $siteObjs)
    {
        # DC сайта — по конфигурации леса: так сайт не выглядит пустым, когда выбран один домен
        $siteDcs = @($forestDcs | Where-Object { $_.Site -eq $site.Name } | ForEach-Object -MemberName Short | Sort-Object)
        $siteNets = @($snap.Subnets | Where-Object { $_.Site -eq $site.Name } | ForEach-Object -MemberName Name)
        [pscustomobject]@{ Name=$site.Name; DCs=$siteDcs; Subnets=$siteNets }
    }
    $snap.Sites = @($sites)

    $linkProps = 'SitesIncluded', 'Cost', 'ReplicationFrequencyInMinutes'
    $links =
    foreach ($l in Get-ADReplicationSiteLink @Params -Filter * -Properties $linkProps)
    {
        [pscustomobject] `
        @{
            Name  = $l.Name
            Cost  = $l.Cost
            Freq  = $l.ReplicationFrequencyInMinutes
            Sites = @($l.SitesIncluded | ForEach-Object { Get-Rdn $_ 0 })
        }
    }
    $snap.Links = @($links)

    $conns =
    foreach ($c in Get-ADReplicationConnection @Params -Filter *)
    {
        $from = Get-ServerHost $c.ReplicateFromDirectoryServer $srvMap
        $to = Get-ServerHost $c.ReplicateToDirectoryServer $srvMap
        [pscustomobject]@{ From=$from; To=$to }
    }
    $snap.Conns = @($conns)

    # Разделы приложений (DNS-зоны и свои): systemFlags с битом 4 — раздел не реплицируется в GC
    try
    {
        $partParams =
        @{
            SearchBase  = "CN=Partitions,$cfgNc"
            SearchScope = 'OneLevel'
            Filter      = "objectClass -eq 'crossRef'"
            Properties  = 'nCName', 'systemFlags', 'msDS-NC-Replica-Locations'
        }
        $parts =
        foreach ($ref in Get-ADObject @Params @partParams)
        {
            if (-not ([int]$ref.systemFlags -band 4)) { continue }
            $partName = ("$($ref.nCName)" -split ',' | ForEach-Object { $_ -replace '^DC=' }) -join '.'
            $replicas = @($ref.'msDS-NC-Replica-Locations' | ForEach-Object { Get-ServerHost $_ $srvMap } | Sort-Object)
            [pscustomobject]@{ Name=$partName; Replicas=$replicas }
        }
        $snap.Partitions = @($parts)
    }
    catch
    {
        Write-Warning -Message "Разделы приложений: $($_.Exception.Message)"
    }

    $pks = "CN=Public Key Services,CN=Services,$cfgNc"
    $caProps = 'cACertificate', 'dNSHostName', 'certificateTemplates'
    try
    {
        $issuingParams =
        @{
            SearchBase  = "CN=Enrollment Services,$pks"
            SearchScope = 'OneLevel'
            Filter      = "objectClass -eq 'pKIEnrollmentService'"
            Properties  = $caProps
        }
        $rootParams =
        @{
            SearchBase  = "CN=Certification Authorities,$pks"
            SearchScope = 'OneLevel'
            Filter      = "objectClass -eq 'certificationAuthority'"
            Properties  = $caProps
        }
        $tplParams =
        @{
            SearchBase  = "CN=Certificate Templates,$pks"
            SearchScope = 'OneLevel'
            Filter      = "objectClass -eq 'pKICertificateTemplate'"
        }
        $issuing = @(Get-ADObject @Params @issuingParams | ForEach-Object { Get-CaInfo $_ 'issuing' })
        $thumbs = @($issuing | ForEach-Object -MemberName Thumb)
        $subjects = @($issuing | ForEach-Object -MemberName Subject)

        # Корневой CA, который сам выдаёт сертификаты, есть в обоих контейнерах; на схеме он нужен один раз
        $roots = @(Get-ADObject @Params @rootParams |
            ForEach-Object { Get-CaInfo $_ 'root' } |
            Where-Object { $thumbs -notcontains $_.Thumb -and $subjects -notcontains $_.Subject })
        $snap.Ca = $issuing + $roots
        $snap.Templates = @(Get-ADObject @Params @tplParams).Count
    }
    catch
    {
        Write-Warning -Message "PKI: $($_.Exception.Message)"
    }

    $org = $null
    try
    {
        $orgParams =
        @{
            SearchBase  = "CN=Microsoft Exchange,CN=Services,$cfgNc"
            SearchScope = 'OneLevel'
            Filter      = "objectClass -eq 'msExchOrganizationContainer'"
        }
        $org = Get-ADObject @Params @orgParams | Select-Object -First 1
    }
    catch { }
    if ($org)
    {
        try
        {
            $exParams = @{ SearchBase=$org.DistinguishedName } + $Params
            $exSchema = $null
            try
            {
                $verDn = "CN=ms-Exch-Schema-Version-Pt,$schemaNc"
                $exSchema = (Get-ADObject @Params -Identity $verDn -Properties rangeUpper).rangeUpper
            }
            catch { }

            $roleNames = @{ 2='MBX'; 4='CAS'; 16='UM'; 32='HUB'; 64='EDGE' }
            $srvProps =
                'serialNumber', 'msExchServerSite', 'msExchMDBAvailabilityGroupLink',
                'msExchCurrentServerRoles', 'networkAddress'
            $servers =
            foreach ($exSrv in Get-ADObject @exParams -Filter "objectClass -eq 'msExchExchangeServer'" -Properties $srvProps)
            {
                $mask = [int]$exSrv.msExchCurrentServerRoles
                $fqdn = @($exSrv.networkAddress) | Where-Object { $_ -like 'ncacn_ip_tcp:*' } | Select-Object -First 1
                $serial = @($exSrv.serialNumber) | Select-Object -First 1

                # С Exchange 2013 роли слиты: Mailbox несёт CAS и транспорт, отдельно бывают только Edge и CAS 2013
                $roles =
                if ($serial -match 'Version 1[5-9]\.')
                {
                    if ($mask -band 64) { 'EDGE' } elseif ($mask -band 2) { 'MBX' } elseif ($mask -band 4) { 'CAS' }
                }
                else
                {
                    foreach ($bit in 2, 4, 16, 32, 64)
                    {
                        if ($mask -band $bit) { $roleNames[$bit] }
                    }
                }

                [pscustomobject] `
                @{
                    Name    = $exSrv.Name
                    Fqdn    = "$fqdn" -replace '^ncacn_ip_tcp:'
                    Roles   = @($roles) -join ', '
                    Version = ConvertTo-ExVersion $serial
                    Site    = Get-Rdn $exSrv.msExchServerSite 0
                    Dag     = Get-Rdn $exSrv.msExchMDBAvailabilityGroupLink 0
                }
            }

            $dags = @(Get-ADObject @exParams -Filter "objectClass -eq 'msExchMDBAvailabilityGroup'" | ForEach-Object -MemberName Name)
            $snap.Exchange =
            [pscustomobject] `
            @{
                Org     = $org.Name
                Schema  = $exSchema
                Dbs     = @(Get-ADObject @exParams -Filter "objectClass -eq 'msExchPrivateMDB'").Count
                Dags    = $dags
                Servers = @($servers)
            }
        }
        catch
        {
            Write-Warning -Message "Exchange: $($_.Exception.Message)"
        }
    }

    try
    {
        $dhcpParams =
        @{
            SearchBase  = "CN=NetServices,CN=Services,$cfgNc"
            SearchScope = 'OneLevel'
            Filter      = "objectClass -eq 'dHCPClass'"
        }
        $snap.Dhcp = @(Get-ADObject @Params @dhcpParams |
            Where-Object { $_.Name -ne 'DhcpRoot' } |
            ForEach-Object -MemberName Name |
            Sort-Object)
    }
    catch { }
    Write-Progress -Activity 'ADAtlas: сбор данных' -Completed

    # Опрос каждого DC: заодно видно, кто недоступен
    $i = 0
    foreach ($dc in $snap.DCs)
    {
        Write-Progress -Activity 'Опрос контроллеров' -Status $dc.Name -PercentComplete (100 * $i / $snap.DCs.Count)
        $i++
        try
        {
            $count = 0
            foreach ($f in Get-ADReplicationFailure -Target $dc.Name @Cred)
            {
                $count += $f.FailureCount
            }
            if ($count) { $snap.Fail[$dc.Name] = $count }
        }
        catch
        {
            # Ошибка чтения репликации — ещё не недоступность: RPC может быть закрыт или не хватает прав
            # Недоступен тот DC, который не отвечает и по ADWS
            try
            {
                [void](Get-ADRootDSE -Server $dc.Name @Cred)
                $snap.NoRepl.Add($dc.Name)
            }
            catch
            {
                $snap.Down.Add($dc.Name)
            }
        }
    }
    Write-Progress -Activity 'Опрос контроллеров' -Completed
    $snap
}

#endregion Сбор данных

#region Схемы

# Функция рисует узел схемы: прямоугольник с заголовком в Heads строк и строками под ним. Пустые строки в конце
# не рисуются, а текст встаёт по центру блока: так блоки одной высоты не выглядят полупустыми
function New-SvgBox
{
    param(
        [double]$X, [double]$Y, [int]$Width, [int]$Height,
        [string[]]$Lines, [string]$Class, [string]$Tip, [int]$Heads = 1
    )
    $left  = [int]($X - $Width / 2)
    $top   = [int]($Y - $Height / 2)
    $cx    = [int]$X
    $count = $Lines.Count
    while ($count -gt 1 -and -not $Lines[$count - 1])
    {
        $count--
    }
    $shift = [int](17 * ($Lines.Count - $count) / 2)
    if (-not $Tip) { $Tip = $Lines[0..($count - 1)] -join "`n" }

    $texts =
    for ($i = 0; $i -lt $count; $i++)
    {
        $cls = if ($i -ge $Heads) { 's' } else { 'h' }
        $y = $top + 22 + $shift + 17 * $i
        '<text x="{0}" y="{1}" class="{2}">{3}</text>' -f $cx, $y, $cls, (Protect-Html $Lines[$i])
    }
    $f = '<g class="node {0}"><title>{1}</title><rect x="{2}" y="{3}" width="{4}" height="{5}" rx="10"/>{6}</g>'
    $f -f $Class, (Protect-Html $Tip), $left, $top, $Width, $Height, ($texts -join '')
}

# Функция оценивает ширину подписи в средних буквах: заглавные и цифры шире строчных примерно на четверть
function Get-TextUnits
{
    param([string]$Text)
    $Text.Length + 0.25 * [regex]::Matches($Text, '[A-ZА-ЯЁ0-9]').Count
}

# Функция обрезает подпись до ширины Max многоточием
function Get-ShortUnits
{
    param([string]$Text, [int]$Max)
    if ((Get-TextUnits $Text) -le $Max) { return $Text }
    $cut = $Text
    while ($cut.Length -gt 1 -and (Get-TextUnits ('{0}…' -f $cut)) -gt $Max)
    {
        $cut = $cut.Substring(0, $cut.Length - 1)
    }
    '{0}…' -f $cut.TrimEnd()
}

# Функция делит длинную подпись на строки шириной до Max: по пробелам и после дефисов, как в CORP-ROOT-CA.
# Не поместившийся хвост обрезается многоточием
function Split-SvgText
{
    param([string]$Text, [int]$Max, [int]$Count = 2)
    $lines = [System.Collections.Generic.List[string]]::new()
    $cur = ''
    foreach ($word in ([regex]::Split($Text.Trim(), '(?<=-)|\s+') | Where-Object { $_ }))
    {
        $sep = if (-not $cur -or $cur.EndsWith('-')) { '' } else { ' ' }
        $next = '{0}{1}{2}' -f $cur, $sep, $word
        if ($cur -and $lines.Count -lt $Count - 1 -and (Get-TextUnits $next) -gt $Max)
        {
            $lines.Add($cur)
            $cur = $word
        }
        else { $cur = $next }
    }
    $lines.Add($cur)
    foreach ($line in $lines)
    {
        Get-ShortUnits $line $Max
    }
}

# Функция рисует подпись-«таблетку» на линии
function New-SvgPill
{
    param([double]$X, [double]$Y, [string]$Text)
    $w = [int](6.5 * $Text.Length + 14)
    $f = '<g class="pill"><rect x="{0}" y="{1}" width="{2}" height="20" rx="10"/><text x="{3}" y="{4}">{5}</text></g>'
    $f -f [int]($X - $w / 2), [int]($Y - 10), $w, [int]$X, [int]($Y + 4), (Protect-Html $Text)
}

# Функция рисует легенду схемы списком: образец знака и подпись. Пункт: вид (box — блок, site — рамка сайта,
# line — линия), класс, подпись и необязательный маркер стрелки. Список стоит рядом со схемой, а не внутри неё
function New-SvgLegend
{
    param([object[]]$Items)
    $rows =
    foreach ($item in $Items)
    {
        $kind, $cls, $text = $item[0..2]
        $marker = if ($item.Count -gt 3) { $item[3] } else { '' }
        $sample =
        switch ($kind)
        {
            'line' { '<path class="e {0}" {1} d="M2 9 H38"/>' -f $cls, $marker }
            'site' { '<g class="site"><rect x="6" y="1" width="28" height="16" rx="5"/></g>' }
            default { '<g class="node {0}"><rect x="6" y="1" width="28" height="16" rx="5"/></g>' -f $cls }
        }
        '<li><svg class="d" viewBox="0 0 40 18">{0}</svg>{1}</li>' -f $sample, (Protect-Html $text)
    }
    '<ul class="lgd">{0}</ul>' -f ($rows -join '')
}

# Функция оборачивает фигуры в svg с полями вокруг заданной области; легенда идёт списком после svg
function New-SvgFrame
{
    param([double]$X0, [double]$Y0, [double]$X1, [double]$Y1, [string]$Body, [object[]]$Legend)
    $left = [int]($X0 - 30)
    $top  = [int]($Y0 - 30)
    $vw   = [int]($X1 + 30 - $left)
    $vh   = [int]($Y1 + 30 - $top)

    # Маленькую схему (один сайт, два DC) не растягиваем на весь блок
    if ($vw -lt 520)
    {
        $left -= [int]((520 - $vw) / 2)
        $vw = 520
    }
    if ($vh -lt 300)
    {
        $top -= [int]((300 - $vh) / 2)
        $vh = 300
    }
    $legendHtml = if ($Legend) { New-SvgLegend $Legend } else { '' }
    $f = '<svg class="d" viewBox="{0} {1} {2} {3}" data-w="{2}" data-h="{3}" preserveAspectRatio="xMidYMid meet">{4}</svg>{5}'
    $f -f $left, $top, $vw, $vh, $Body, $legendHtml
}

# Функция строит svg по координатам центров узлов одного размера
function New-Svg
{
    param([hashtable]$Pos, [int]$Width, [int]$Height, [string]$Body, [object[]]$Legend)
    $xs = $Pos.Values | ForEach-Object { $_[0] } | Measure-Object -Minimum -Maximum
    $ys = $Pos.Values | ForEach-Object { $_[1] } | Measure-Object -Minimum -Maximum
    $halfW = $Width / 2
    $halfH = $Height / 2
    New-SvgFrame ($xs.Minimum - $halfW) ($ys.Minimum - $halfH) ($xs.Maximum + $halfW) ($ys.Maximum + $halfH) $Body $Legend
}

# Функция возвращает атрибуты стрелок доверия по его направлению
function Get-TrustMarker
{
    param([string]$Direction)
    switch ($Direction)
    {
        'Outbound' { 'marker-end="url(#m3)"' }
        'Inbound'  { 'marker-start="url(#m3)"' }
        default    { 'marker-start="url(#m3)" marker-end="url(#m3)"' }
    }
}

# Функция рисует схему леса: дерево доменов и доверия с внешними лесами и доменами
# Лесные доверия корня — рядом над корнем, остальные внешние доверия — листьями под своим доменом:
# так линии идут вдоль дерева и не проходят сквозь блоки
function New-ForestSvg
{
    param($Snap)
    if (-not @($Snap.Domains).Count) { return }
    $boxW = 240
    $boxH = 76
    $extH = 52
    $gapX = 40
    $gapY = 70
    $names = @($Snap.Domains | ForEach-Object -MemberName Name)

    # Внешние узлы: над корнем или под доменом, откуда идёт первое доверие
    $ext = @(Get-ExternalTrust $Snap)
    $top = [System.Collections.Generic.List[string]]::new()
    $owner = @{}
    foreach ($t in ($ext | Sort-Object -Property To))
    {
        if ($owner.ContainsKey($t.To) -or $top.Contains($t.To)) { continue }
        if ($t.Forest -and $t.From -eq $Snap.Root) { $top.Add($t.To) }
        else { $owner[$t.To] = $t.From }
    }

    # Дерево по родителям: ширина узла = сумма ширин потомков, родитель над центром своих детей
    $kids = @{}
    $roots = [System.Collections.Generic.List[string]]::new()
    $addKid =
    {
        param([string]$Parent, [string]$Kid)
        if (-not $kids.ContainsKey($Parent)) { $kids[$Parent] = [System.Collections.Generic.List[string]]::new() }
        $kids[$Parent].Add($Kid)
    }
    foreach ($d in ($Snap.Domains | Sort-Object -Property Name))
    {
        if ($d.Parent -and $names -contains $d.Parent) { & $addKid $d.Parent $d.Name }
        else { $roots.Add($d.Name) }
    }
    foreach ($key in ($owner.Keys | Sort-Object))
    {
        & $addKid $owner[$key] "|$key"
    }
    $roots = @($roots | Sort-Object -Property { $_ -ne $Snap.Root }, { $_ })

    $getWidth =
    {
        param([string]$Name)
        $sum = 0
        foreach ($c in $kids[$Name])
        {
            $sum += & $getWidth $c
        }
        [math]::Max($boxW + $gapX, $sum)
    }
    $pos = @{}
    $place =
    {
        param([string]$Name, [double]$Left, [int]$Level)
        $pos[$Name] = @([int]($Left + (& $getWidth $Name) / 2), [int]($Level * ($boxH + $gapY)))
        foreach ($c in $kids[$Name])
        {
            & $place $c $Left ($Level + 1)
            $Left += & $getWidth $c
        }
    }
    $x = 0
    foreach ($r in $roots)
    {
        & $place $r $x 0
        $x += & $getWidth $r
    }

    # Ряд лесных доверий над корнем; длинный ряд делится на два со сдвигом, чтобы линии шли между блоками
    $rootX = $pos[$roots[0]][0]
    $perRow = if ($top.Count -gt 6) { [math]::Ceiling($top.Count / 2) } else { $top.Count }
    $step = $boxW + $gapX
    for ($i = 0; $i -lt $top.Count; $i++)
    {
        $row = [math]::Floor($i / [math]::Max(1, $perRow))
        $col = $i % [math]::Max(1, $perRow)
        $inRow = [math]::Min($perRow, $top.Count - $row * $perRow)
        $shift = if ($row) { $step / 2 } else { 0 }
        $ex = $rootX - ($inRow - 1) * $step / 2 + $col * $step + $shift
        $ey = -($boxH / 2 + $gapY + 30 + $extH / 2) - $row * ($extH + 40)
        $pos["^$($top[$i])"] = @([int]$ex, [int]$ey)
    }

    $edges =
    foreach ($d in $Snap.Domains)
    {
        if (-not ($d.Parent -and $pos.ContainsKey($d.Parent))) { continue }
        $a = $pos[$d.Parent]
        $b = $pos[$d.Name]
        $y1 = [int]($a[1] + $boxH / 2)
        $y2 = [int]($b[1] - $boxH / 2)
        $m = [int](($y1 + $y2) / 2)
        $tip = Protect-Html ('{0} → {1}' -f $d.Parent, $d.Name)
        '<path class="e" d="M{0} {1} C{0} {2} {3} {2} {3} {4}"><title>{5}</title></path>' -f $a[0], $y1, $m, $b[0], $y2, $tip
    }

    # Корни других деревьев стоят в одном ряду с корнем леса. Соседний связан прямой линией между боковыми
    # кромками, дальние — дугами от правой кромки корня, каждая следующая выше: линии не идут сквозь блоки
    $k = 0
    $arcs =
    foreach ($r in $roots)
    {
        if ($r -eq $Snap.Root -or -not $pos.ContainsKey($Snap.Root)) { continue }
        $a = $pos[$Snap.Root]
        $b = $pos[$r]
        $tip = Protect-Html ('{0} ⇄ {1} · другое дерево леса' -f $Snap.Root, $r)
        if (-not $k)
        {
            $f = '<path class="e tree" d="M{0} {1} H{2}"><title>{3}</title></path>'
            $f -f [int]($a[0] + $boxW / 2), $a[1], [int]($b[0] - $boxW / 2), $tip
        }
        else
        {
            $x1 = [int]($a[0] + $boxW / 2 - 16)
            $y1 = [int]($a[1] - $boxH / 2)
            $lift = $y1 - 24 - 18 * $k
            $f = '<path class="e tree" d="M{0} {1} V{2} H{3} V{1}"><title>{4}</title></path>'
            $f -f $x1, $y1, $lift, [int]$b[0], $tip
        }
        $k++
    }

    # Доверия: к листу — вниз от домена, к ряду над корнем — вверх, остальные — дугой сбоку
    $topOrder = @($top | Sort-Object -Property { $pos["^$_"][0] })
    $trustEdges =
    foreach ($t in $ext)
    {
        if (-not $pos.ContainsKey($t.From)) { continue }
        $marks = Get-TrustMarker $t.Direction
        $tip = Protect-Html ('{0} → {1} · {2} · {3}' -f $t.From, $t.To, $t.Direction, $t.Type)
        $a = $pos[$t.From]
        if ($top.Contains($t.To) -and $t.From -eq $Snap.Root)
        {
            # Точки выхода идут по верхней кромке корня в том же порядке слева направо, что и блоки над ним:
            # так линии не перекрещиваются
            $b = $pos["^$($t.To)"]
            $rank = [array]::IndexOf($topOrder, $t.To)
            $sx = [int]($a[0] - $boxW / 2 + $boxW * ($rank + 1) / ($top.Count + 1))
            $y1 = [int]($a[1] - $boxH / 2)
            $y2 = [int]($b[1] + $extH / 2)
            $m = [int](($y1 + $y2) / 2)
            $f = '<path class="e t" {0} d="M{1} {2} C{1} {3} {4} {3} {4} {5}"><title>{6}</title></path>'
            $f -f $marks, $sx, $y1, $m, $b[0], $y2, $tip
            continue
        }
        $key = "|$($t.To)"
        if (-not $pos.ContainsKey($key)) { $key = "^$($t.To)" }
        $b = $pos[$key]
        if ($owner[$t.To] -eq $t.From)
        {
            $y1 = [int]($a[1] + $boxH / 2)
            $y2 = [int]($b[1] - $extH / 2)
            $m = [int](($y1 + $y2) / 2)
            $f = '<path class="e t" {0} d="M{1} {2} C{1} {3} {4} {3} {4} {5}"><title>{6}</title></path>'
            $f -f $marks, $a[0], $y1, $m, $b[0], $y2, $tip
            continue
        }

        # Второе доверие к тому же узлу: от боковой кромки домена дугой
        $side = if ($b[0] -ge $a[0]) { 1 } else { -1 }
        $x1 = [int]($a[0] + $side * $boxW / 2)
        $x2 = [int]($b[0] - $side * $boxW / 2)
        $f = '<path class="e t" {0} d="M{1} {2} C{3} {2} {3} {4} {5} {4}"><title>{6}</title></path>'
        $f -f $marks, $x1, $a[1], [int](($x1 + $x2) / 2), $b[1], $x2, $tip
    }

    $nodes =
    foreach ($d in $Snap.Domains)
    {
        $mode = $d.Mode -replace '^Windows(.+?)Domain$', '$1'
        $cls = if ($d.Name -eq $Snap.Root) { 'root' } else { '' }
        $info = 'DC {0} · {1:N0} польз. · {2:N0} ПК' -f $d.DCs, $d.Users, $d.Comps
        $lines = (Get-Short $d.Name 30), ('{0} · уровень {1}' -f $d.NetBIOS, $mode), $info
        New-SvgBox $pos[$d.Name][0] $pos[$d.Name][1] $boxW $boxH $lines $cls
    }
    $extNodes =
    foreach ($key in @($pos.Keys | Where-Object { $_ -match '^[|^]' }))
    {
        $e = $key.Substring(1)
        $isForest = @($ext | Where-Object { $_.To -eq $e -and $_.Forest }).Count
        $kind = if ($isForest) { 'доверие леса' } else { 'внешнее доверие' }
        New-SvgBox $pos[$key][0] $pos[$key][1] $boxW $extH @((Get-Short $e 30), $kind) 'ext'
    }

    # Рамка считается по самым большим блокам, ряд над корнем учитывается отдельно
    $xs = $pos.Values | ForEach-Object { $_[0] } | Measure-Object -Minimum -Maximum
    $ys = $pos.Values | ForEach-Object { $_[1] } | Measure-Object -Minimum -Maximum
    $y0 = [math]::Min($ys.Minimum - $extH / 2, -$boxH / 2 - 70)
    $legend =
        @('box', 'root', 'корень леса'), @('box', '', 'домен леса'), @('box', 'ext', 'другой лес или внешний домен'),
        @('line', '', 'родитель — дочерний домен'), @('line', 'tree', 'другое дерево этого леса'),
        @('line', 't', 'доверие, стрелка — к тому, кому доверяют', 'marker-end="url(#m3)"')
    $body = @($edges) + @($arcs) + @($trustEdges) + @($nodes) + @($extNodes)
    New-SvgFrame ($xs.Minimum - $boxW / 2) $y0 ($xs.Maximum + $boxW / 2) ($ys.Maximum + $boxH / 2) ($body -join '') $legend
}

# Функция строит дерево сайтов по связям: корень — сайт в центре сети (меньше всего шагов до самого дальнего),
# дальше обход в ширину. Возвращает соседей, родителя, глубину, детей, корень дерева каждого сайта и сайты без связей
function Get-SiteTree
{
    param($Snap)
    $sites = @($Snap.Sites | Sort-Object -Property Name)

    # Граф связей: связь трёх и более сайтов соединяет первый сайт с остальными
    $adj = @{}
    foreach ($s in $sites)
    {
        $adj[$s.Name] = [System.Collections.Generic.List[string]]::new()
    }
    foreach ($l in $Snap.Links)
    {
        $ls = @($l.Sites | Where-Object { $adj.ContainsKey($_) })
        for ($i = 1; $i -lt $ls.Count; $i++)
        {
            if (-not $adj[$ls[0]].Contains($ls[$i])) { $adj[$ls[0]].Add($ls[$i]) }
            if (-not $adj[$ls[$i]].Contains($ls[0])) { $adj[$ls[$i]].Add($ls[0]) }
        }
    }

    # Центр — сайт, от которого дальше всего до остальных меньше всего шагов; при равенстве — с большим числом связей
    $reach = @{}
    foreach ($s in $sites)
    {
        $dist = @{ $s.Name = 0 }
        $queue = [System.Collections.Generic.Queue[string]]::new()
        $queue.Enqueue($s.Name)
        while ($queue.Count)
        {
            $cur = $queue.Dequeue()
            foreach ($n in $adj[$cur])
            {
                if ($dist.ContainsKey($n)) { continue }
                $dist[$n] = $dist[$cur] + 1
                $queue.Enqueue($n)
            }
        }
        $reach[$s.Name] = ($dist.Values | Measure-Object -Maximum).Maximum
    }

    # Обход в ширину от центра; несвязанные части — отдельными деревьями
    $parent = @{}
    $depth = @{}
    $kids = @{}
    $treeOf = @{}
    $order = @($sites | Sort-Object -Property { $reach[$_.Name] }, { -$adj[$_.Name].Count }, { -@($_.DCs).Count }, Name | ForEach-Object -MemberName Name)
    $roots = [System.Collections.Generic.List[string]]::new()
    $alone = [System.Collections.Generic.List[string]]::new()
    foreach ($start in $order)
    {
        if ($depth.ContainsKey($start)) { continue }
        if (-not $adj[$start].Count)
        {
            $alone.Add($start)
            continue
        }
        $roots.Add($start)
        $depth[$start] = 0
        $treeOf[$start] = $start
        $queue = [System.Collections.Generic.Queue[string]]::new()
        $queue.Enqueue($start)
        while ($queue.Count)
        {
            $cur = $queue.Dequeue()
            $kids[$cur] = [System.Collections.Generic.List[string]]::new()
            foreach ($n in ($adj[$cur] | Sort-Object -Property { -$adj[$_].Count }, { $_ }))
            {
                if ($depth.ContainsKey($n)) { continue }
                $depth[$n] = $depth[$cur] + 1
                $parent[$n] = $cur
                $treeOf[$n] = $start
                $kids[$cur].Add($n)
                $queue.Enqueue($n)
            }
        }
    }

    @{ Adj=$adj; Parent=$parent; Depth=$depth; Kids=$kids; TreeOf=$treeOf; Roots=$roots; Alone=$alone }
}

# Функция рисует схему сайтов и связей сайтов радиальным деревом: в центре сайт с наибольшим числом связей,
# вокруг — сайты, связанные с ним, дальше — их филиалы. Каждая ветка получает сектор по числу своих листьев,
# поэтому регионы не перемешиваются, а линии идут от центра наружу и не пересекают блоки
function New-SitesSvg
{
    param($Snap)
    $boxH = 46
    $kx   = 1.6
    $ring = 130
    $sites = @($Snap.Sites | Sort-Object -Property Name)
    if (-not $sites.Count) { return }

    # Ширина блока — по самому длинному имени сайта (8 px на знак жирного заголовка), но не шире 360 px
    $longest = ($sites | ForEach-Object { "$($_.Name)".Length } | Measure-Object -Maximum).Maximum
    $boxW = [int][math]::Min(360, [math]::Max(170, 8 * $longest + 28))
    $nameMax = [int](($boxW - 28) / 8)

    $tree = Get-SiteTree $Snap
    $adj = $tree.Adj
    $parent = $tree.Parent
    $depth = $tree.Depth
    $kids = $tree.Kids
    $treeOf = $tree.TreeOf
    $roots = $tree.Roots
    $alone = $tree.Alone

    $leaves = @{}
    $countLeaves =
    {
        param([string]$Name)
        $sum = 0
        foreach ($c in $kids[$Name])
        {
            $sum += & $countLeaves $c
        }
        $leaves[$Name] = [math]::Max(1, $sum)
        $leaves[$Name]
    }
    $angle = @{}
    $setAngle =
    {
        param([string]$Name, [double]$From, [double]$Span)
        $angle[$Name] = $From + $Span / 2
        $a = $From
        foreach ($c in $kids[$Name])
        {
            $part = $Span * $leaves[$c] / $leaves[$Name]
            & $setAngle $c $a $part
            $a += $part
        }
    }

    # Радиус каждого кольца растёт, пока блоки на нём не перестанут перекрываться
    $pos = @{}
    $offsetX = 0
    foreach ($root in $roots)
    {
        [void](& $countLeaves $root)
        & $setAngle $root (-[math]::PI / 2) (2 * [math]::PI)
        $members = @($treeOf.Keys | Where-Object { $treeOf[$_] -eq $root })
        $local = @{}
        $local[$root] = @(0, 0)
        $maxDepth = ($members | ForEach-Object { $depth[$_] } | Measure-Object -Maximum).Maximum
        $radius = 0
        for ($d = 1; $d -le $maxDepth; $d++)
        {
            $level = @($members | Where-Object { $depth[$_] -eq $d } | Sort-Object -Property { $angle[$_] })
            $stagger = $level.Count -gt 10 -and -not @($level | Where-Object { $kids[$_].Count }).Count
            $radius = [math]::Max($radius + $ring, $ring * 1.3)
            for ($try = 0; $try -lt 80; $try++)
            {
                for ($i = 0; $i -lt $level.Count; $i++)
                {
                    $r = $radius
                    if ($stagger -and $i % 2) { $r += $ring * 0.7 }
                    $local[$level[$i]] = @(($r * $kx * [math]::Cos($angle[$level[$i]])), ($r * [math]::Sin($angle[$level[$i]])))
                }
                $clash = $false
                $placed = @($local.Keys)
                foreach ($a in $level)
                {
                    foreach ($b in $placed)
                    {
                        if ($a -eq $b) { continue }
                        $dx = [math]::Abs($local[$a][0] - $local[$b][0])
                        $dy = [math]::Abs($local[$a][1] - $local[$b][1])
                        if ($dx -lt $boxW + 16 -and $dy -lt $boxH + 14)
                        {
                            $clash = $true
                            break
                        }
                    }
                    if ($clash) { break }
                }
                if (-not $clash) { break }
                $radius *= 1.08
            }
            if ($stagger) { $radius += $ring * 0.7 }
        }

        # Деревья ставятся слева направо
        $xs = $local.Values | ForEach-Object { $_[0] } | Measure-Object -Minimum -Maximum
        foreach ($key in $local.Keys)
        {
            $pos[$key] = @([int]($local[$key][0] - $xs.Minimum + $offsetX), [int]$local[$key][1])
        }
        $offsetX += $xs.Maximum - $xs.Minimum + $boxW + 80
    }

    # Сайты без связей — рядом под схемой
    $bottom = 0
    if ($pos.Count) { $bottom = ($pos.Values | ForEach-Object { $_[1] } | Measure-Object -Maximum).Maximum + $boxH + 70 }
    $perRow = [math]::Max(4, [math]::Ceiling([math]::Sqrt($alone.Count * 3)))
    for ($i = 0; $i -lt $alone.Count; $i++)
    {
        $pos[$alone[$i]] = @([int](($i % $perRow) * ($boxW + 20)), [int]($bottom + [math]::Floor($i / $perRow) * ($boxH + 20)))
    }
    # Единственный сайт леса связи и не нужны: он и есть центральный, подпись «без связей» его только путает
    $single = @($sites).Count -eq 1
    $aloneLabel = ''
    if ($alone.Count -and -not $single)
    {
        $aloneLabel = '<text class="lbl" x="{0}" y="{1}">Сайты без связей</text>' -f [int](-$boxW / 2), [int]($bottom - $boxH / 2 - 12)
    }

    # Подписи стоимости только у связей, которые отличаются от обычной: обычная указана в углу
    $labels = @($Snap.Links | ForEach-Object { '{0} · {1} мин' -f $_.Cost, $_.Freq })
    $common = $labels | Group-Object | Sort-Object -Property Count -Descending | Select-Object -First 1
    $links =
    foreach ($l in $Snap.Links)
    {
        $pts = @($l.Sites | Where-Object { $pos.ContainsKey($_) } | ForEach-Object { , $pos[$_] })
        if ($pts.Count -lt 2) { continue }
        $label = '{0} · {1} мин' -f $l.Cost, $l.Freq
        $tip = '<title>{0}</title>' -f (Protect-Html ('{0}: {1} · стоимость {2}, раз в {3} мин' -f $l.Name, ($l.Sites -join ', '), $l.Cost, $l.Freq))
        $showPill = $Snap.Links.Count -le 12 -or $label -ne $common.Name
        if ($pts.Count -eq 2)
        {
            $a = $pts[0]
            $b = $pts[1]
            $tree = ($parent[$l.Sites[1]] -eq $l.Sites[0]) -or ($parent[$l.Sites[0]] -eq $l.Sites[1])
            if ($tree)
            {
                '<line class="e x" x1="{0}" y1="{1}" x2="{2}" y2="{3}">{4}</line>' -f $a[0], $a[1], $b[0], $b[1], $tip
                if ($showPill) { New-SvgPill (($a[0] + $b[0]) / 2) (($a[1] + $b[1]) / 2) $label }
                continue
            }

            # Связь вне дерева выгибается, чтобы не лечь на радиальные линии
            $mx = ($a[0] + $b[0]) / 2
            $my = ($a[1] + $b[1]) / 2
            $len = [math]::Max(1, [math]::Sqrt(($b[0] - $a[0]) * ($b[0] - $a[0]) + ($b[1] - $a[1]) * ($b[1] - $a[1])))
            $qx = [int]($mx - ($b[1] - $a[1]) / $len * $len * 0.25)
            $qy = [int]($my + ($b[0] - $a[0]) / $len * $len * 0.25)
            '<path class="e x alt" d="M{0} {1} Q{2} {3} {4} {5}">{6}</path>' -f $a[0], $a[1], $qx, $qy, $b[0], $b[1], $tip
            if ($showPill) { New-SvgPill (($mx + $qx) / 2) (($my + $qy) / 2) $label }
            continue
        }
        $hx = [int](($pts | ForEach-Object { $_[0] } | Measure-Object -Average).Average)
        $hy = [int](($pts | ForEach-Object { $_[1] } | Measure-Object -Average).Average)
        foreach ($pt in $pts)
        {
            '<line class="e x alt" x1="{0}" y1="{1}" x2="{2}" y2="{3}">{4}</line>' -f $hx, $hy, $pt[0], $pt[1], $tip
        }
        New-SvgPill $hx $hy ('{0} · {1}' -f $l.Name, $label)
    }

    $nodes =
    foreach ($s in $sites)
    {
        $n = @($s.DCs).Count
        $nets = @($s.Subnets)
        $info = if ($n) { "DC $n" } else { 'нет DC' }
        $info += if ($nets.Count) { " · подсетей $($nets.Count)" } else { ' · ⚠ нет подсетей' }
        $central = $single -or $roots -contains $s.Name
        $cls = if (-not $nets.Count) { 'warn' } elseif (-not $n) { 'empty' } elseif ($central) { 'root' } else { '' }
        $dcList = if ($n) { $s.DCs -join ', ' } else { 'нет' }
        $netList = if ($nets.Count) { $nets -join ', ' } else { 'нет' }
        $tip = "{0}`nDC: {1}`nПодсети: {2}" -f $s.Name, $dcList, $netList
        New-SvgBox $pos[$s.Name][0] $pos[$s.Name][1] $boxW $boxH @((Get-Short $s.Name $nameMax), $info) $cls $tip
    }

    $linkText = 'связь сайтов'
    if ($common -and $Snap.Links.Count -gt 12) { $linkText = 'связь сайтов, без подписи — {0}' -f $common.Name }
    $xs = $pos.Values | ForEach-Object { $_[0] } | Measure-Object -Minimum -Maximum
    $ys = $pos.Values | ForEach-Object { $_[1] } | Measure-Object -Minimum -Maximum
    $keys =
        @('box', 'root', 'центральный сайт'), @('box', '', 'сайт с DC'), @('box', 'empty', 'сайт без DC'),
        @('box', 'warn', 'сайт без подсетей'), @('line', 'x', $linkText), @('line', 'x alt', 'связь вне дерева или общая связь трёх и более сайтов')
    $body = @($links) + @($nodes) + @($aloneLabel)
    New-SvgFrame ($xs.Minimum - $boxW / 2) ($ys.Minimum - $boxH / 2 - 30) ($xs.Maximum + $boxW / 2) ($ys.Maximum + $boxH / 2) ($body -join '') $keys
}

# Функция рисует схему репликации: рамки сайтов с DC, разложенные по дереву связей сайтов
# Центральный сайт сверху, под ним колонка на каждую ветку, внутри колонки — сайты ветки с отступом по глубине
# Линия к сайту идёт по левому краю колонки, поэтому не проходит сквозь рамки. Соединения DC разных сайтов
# сведены в одну линию между сайтами, подробности — во всплывающей подсказке
function New-ReplSvg
{
    param($Snap)
    $boxW   = 140
    $boxH   = 46
    $gap    = 16
    $pad    = 14
    $head   = 30
    $indent = 28
    $colGap = 50
    $rowGap = 26
    $dcs = @($Snap.DCs)
    if (-not $dcs.Count) { return }

    $bySite = @{}
    foreach ($grp in ($dcs | Group-Object -Property Site))
    {
        $bySite[$grp.Name] = @($grp.Group | Sort-Object -Property Short)
    }
    $tree = Get-SiteTree $Snap
    $kids = $tree.Kids

    # В схеме только сайты с DC и сайты, через которые к ним идёт связь
    $keep = @{}
    $mark =
    {
        param([string]$Name)
        $has = $bySite.ContainsKey($Name)
        foreach ($c in $kids[$Name])
        {
            if (& $mark $c) { $has = $true }
        }
        $keep[$Name] = $has
        $has
    }
    foreach ($r in $tree.Roots)
    {
        [void](& $mark $r)
    }

    $size =
    {
        param([string]$Name, [int]$MaxCols)
        $n = if ($bySite.ContainsKey($Name)) { $bySite[$Name].Count } else { 0 }
        $cols = [math]::Max(1, [math]::Min($n, $MaxCols))
        $rows = [math]::Max(1, [math]::Ceiling($n / $cols))

        # Рамка не уже подписи «сайт · DC: n»: 7 px на знак и поля
        $w = [math]::Max($cols * $boxW + ($cols - 1) * $gap + 2 * $pad, 7 * ('{0} · DC: {1}' -f $Name, $n).Length + 30)
        @($cols, [int]$w, [int]($head + $rows * $boxH + ($rows - 1) * $gap + $pad))
    }

    $pos = @{}
    $frame = @{}
    $place =
    {
        param([string]$Name, [double]$X, [double]$Y, [int]$MaxCols)
        $cols, $w, $h = & $size $Name $MaxCols
        $frame[$Name] = @([int]$X, [int]$Y, $w, $h)
        $k = 0
        foreach ($dc in @($bySite[$Name] | Where-Object { $_ }))
        {
            $px = $X + $pad + ($k % $cols) * ($boxW + $gap) + $boxW / 2
            $py = $Y + $head + [math]::Floor($k / $cols) * ($boxH + $gap) + $boxH / 2
            $pos[$dc.Name] = @([int]$px, [int]$py)
            $k++
        }
    }

    # Ветка дерева сверху вниз: сайт, затем его потомки с отступом
    $stack =
    {
        param([string]$Name, [double]$X, [double]$Y, [int]$Level)
        & $place $Name ($X + $Level * $indent) $Y 2
        $Y += $frame[$Name][3] + $rowGap
        foreach ($c in ($kids[$Name] | Where-Object { $keep[$_] }))
        {
            $Y = & $stack $c $X $Y ($Level + 1)
        }
        $Y
    }

    $x = 0
    $bottom = 0
    $right = 0
    foreach ($r in ($tree.Roots | Where-Object { $keep[$_] }))
    {
        & $place $r $x 0 4
        $top = $frame[$r][3] + 50
        $cx = $x
        foreach ($c in ($kids[$r] | Where-Object { $keep[$_] }))
        {
            $end = & $stack $c $cx $top 0
            $bottom = [math]::Max($bottom, $end)
            $widest = ($frame.Keys | Where-Object { $frame[$_][0] -ge $cx } | ForEach-Object { $frame[$_][0] + $frame[$_][2] } | Measure-Object -Maximum).Maximum
            $cx = $widest + $colGap
        }
        $bottom = [math]::Max($bottom, $frame[$r][3])
        $x = [math]::Max($cx, $x + $frame[$r][2] + $colGap)
        $right = $x - $colGap
    }

    # Сайты с DC без связей — строкой под схемой
    $y = $bottom + 30
    $ax = 0
    foreach ($name in ($bySite.Keys | Where-Object { -not $frame.ContainsKey($_) } | Sort-Object))
    {
        & $place $name $ax $y 2
        $ax += $frame[$name][2] + $colGap
        $bottom = [math]::Max($bottom, $y + $frame[$name][3])
    }
    $right = [math]::Max($right, $ax - $colGap)

    # Соединения: внутри сайта — стрелки между DC, между сайтами — сводка по паре сайтов
    $siteOf = @{}
    $shortOf = @{}
    foreach ($dc in $dcs)
    {
        $siteOf[$dc.Name] = $dc.Site
        $shortOf[$dc.Name] = $dc.Short
    }
    $pairs = @{}
    $cross = @{}
    foreach ($c in $Snap.Conns)
    {
        if (-not ($pos.ContainsKey($c.From) -and $pos.ContainsKey($c.To)) -or $c.From -eq $c.To) { continue }
        $sa = $siteOf[$c.From]
        $sb = $siteOf[$c.To]
        if ($sa -eq $sb)
        {
            $pairs["$($c.From)>$($c.To)"] = $true
            continue
        }
        $key = @($sa, $sb | Sort-Object) -join '>'
        if (-not $cross.ContainsKey($key)) { $cross[$key] = [System.Collections.Generic.List[string]]::new() }
        $cross[$key].Add(('{0} → {1}' -f $shortOf[$c.From], $shortOf[$c.To]))
    }

    $done = @{}
    $inner =
    foreach ($key in $pairs.Keys)
    {
        $a, $b = $key -split '>'
        if ($done.ContainsKey("$b>$a")) { continue }
        $done[$key] = $true
        $x1, $y1 = $pos[$a]
        $x2, $y2 = $pos[$b]
        $len = [math]::Sqrt(($x2 - $x1) * ($x2 - $x1) + ($y2 - $y1) * ($y2 - $y1))
        $ux = ($x2 - $x1) / $len
        $uy = ($y2 - $y1) / $len
        $cut = 1 / [math]::Sqrt([math]::Pow($ux / ($boxW / 2 + 4), 2) + [math]::Pow($uy / ($boxH / 2 + 4), 2))
        $both = $pairs.ContainsKey("$b>$a")
        $start = if ($both) { 'marker-start="url(#m1)"' } else { '' }
        $tip = if ($both) { '{0} ⇄ {1}' -f $shortOf[$a], $shortOf[$b] } else { '{0} → {1}' -f $shortOf[$a], $shortOf[$b] }
        $f = '<line class="e" {0} marker-end="url(#m1)" x1="{1}" y1="{2}" x2="{3}" y2="{4}"><title>{5}</title></line>'
        $f -f $start, [int]($x1 + $ux * $cut), [int]($y1 + $uy * $cut), [int]($x2 - $ux * $cut), [int]($y2 - $uy * $cut), (Protect-Html $tip)
    }

    # Ветки дерева: от корня — общей шиной над колонками, внутри колонки — по левому краю
    $tip =
    {
        param([string]$A, [string]$B)
        $key = @($A, $B | Sort-Object) -join '>'
        $list = if ($cross.ContainsKey($key)) { $cross[$key] } else { @() }
        $text = if ($list.Count) { $list -join "`n" } else { 'нет соединений между DC этих сайтов' }
        '<title>{0}</title>' -f (Protect-Html ("$A — $B`n$text"))
    }
    $wires =
    foreach ($name in @($frame.Keys))
    {
        if (-not $tree.Parent.ContainsKey($name)) { continue }
        $up = $tree.Parent[$name]
        if (-not $frame.ContainsKey($up)) { continue }
        $px, $py, $pw, $ph = $frame[$up]
        $cx, $cy, $cw, $ch = $frame[$name]
        $cls = if ((& $tip $up $name) -match 'нет соединений') { 'e x alt' } else { 'e x' }
        if (-not $tree.Parent.ContainsKey($up))
        {
            $busY = $py + $ph + 25
            $sx = [math]::Min([math]::Max($cx + 20, $px + 20), $px + $pw - 20)
            '<path class="{0}" d="M{1} {2} V{3} H{4} V{5}">{6}</path>' -f $cls, $sx, ($py + $ph), $busY, ($cx + 20), $cy, (& $tip $up $name)
            continue
        }
        $sx = $px + 14
        '<path class="{0}" d="M{1} {2} V{3} H{4}">{5}</path>' -f $cls, $sx, ($py + $ph), ($cy + 15), $cx, (& $tip $up $name)
    }

    # Соединения между сайтами, которые не совпадают с ветками дерева, — пунктирной дугой справа
    $extra =
    foreach ($key in $cross.Keys)
    {
        $a, $b = $key -split '>'
        $isTree = ($tree.Parent[$a] -eq $b) -or ($tree.Parent[$b] -eq $a)
        if ($isTree -or -not ($frame.ContainsKey($a) -and $frame.ContainsKey($b))) { continue }
        $fa = $frame[$a]
        $fb = $frame[$b]
        $x1 = $fa[0] + $fa[2]
        $y1 = $fa[1] + 15
        $x2 = $fb[0] + $fb[2]
        $y2 = $fb[1] + 15
        if ($fb[0] -gt $fa[0] + $fa[2]) { $x2 = $fb[0] }
        $qx = [int](($x1 + $x2) / 2)
        $qy = [int]([math]::Min($y1, $y2) - 40)
        '<path class="e t" d="M{0} {1} Q{2} {3} {4} {5}">{6}</path>' -f $x1, $y1, $qx, $qy, $x2, $y2, (& $tip $a $b)
    }

    $frames =
    foreach ($name in $frame.Keys)
    {
        $fx, $fy, $fw, $fh = $frame[$name]
        $n = if ($bySite.ContainsKey($name)) { $bySite[$name].Count } else { 0 }
        $label = '{0} · DC: {1}' -f (Get-Short $name ([int](($fw - 50) / 7))), $n
        $f = '<g class="site"><title>{0}</title><rect x="{1}" y="{2}" width="{3}" height="{4}" rx="10"/><text x="{5}" y="{6}">{7}</text></g>'
        $f -f (Protect-Html $name), $fx, $fy, $fw, $fh, ($fx + 12), ($fy + 20), (Protect-Html $label)
    }

    $nodes =
    foreach ($dc in $dcs)
    {
        $state = $dc.IP
        $cls = ''
        if ($dc.RODC) { $state = "RODC · $($dc.IP)" }
        if ($Snap.Down -contains $dc.Name)
        {
            $state = '⚠ недоступен'
            $cls = 'bad'
        }
        elseif ($Snap.Fail[$dc.Name])
        {
            $state = '⚠ ошибок: {0}' -f $Snap.Fail[$dc.Name]
            $cls = 'bad'
        }
        $tip = "{0}`n{1}`n{2}`n{3}" -f $dc.Name, $dc.Site, $dc.IP, $dc.OS
        New-SvgBox $pos[$dc.Name][0] $pos[$dc.Name][1] $boxW $boxH @($dc.Short, (Get-Short $state 22)) $cls $tip
    }
    $legend =
        @('site', '', 'сайт'), @('box', '', 'DC'), @('box', 'bad', 'DC недоступен или с ошибками репликации'),
        @('line', '', 'соединение внутри сайта', 'marker-end="url(#m1)"'), @('line', 'x', 'соединения между сайтами'),
        @('line', 'x alt', 'связь сайтов без соединений DC'), @('line', 't', 'соединения в обход связей сайтов')
    $body = @($wires) + @($extra) + @($frames) + @($inner) + @($nodes)
    New-SvgFrame 0 0 $right $bottom ($body -join '') $legend
}

# Функция рисует дерево из узлов с полями Id, Parent, Lines и Cls
function New-TreeSvg
{
    param([object[]]$Nodes, [int]$Width, [int]$Height, [object[]]$Legend)
    $byId = @{}
    foreach ($n in $Nodes)
    {
        $byId[$n.Id] = $n
    }
    $depth = @{}
    foreach ($n in $Nodes)
    {
        $level = 0
        $cur = $n
        while ($cur.Parent -and $byId.ContainsKey($cur.Parent) -and $level -lt 10)
        {
            $level++
            $cur = $byId[$cur.Parent]
        }
        $depth[$n.Id] = $level
    }

    # Узлы ряда идут в порядке своих родителей из ряда выше
    $pos = @{}
    $order = @{}
    $rank =
    {
        $key = "$($_.Parent)"
        if ($order.ContainsKey($key)) { $order[$key] } else { -1 }
    }
    $y = 0
    foreach ($row in ($Nodes | Group-Object -Property { $depth[$_.Id] } | Sort-Object -Property { [int]$_.Name }))
    {
        $i = 0
        foreach ($n in ($row.Group | Sort-Object -Property $rank, Id))
        {
            $pos[$n.Id] = @([int](($i - ($row.Count - 1) / 2) * ($Width + 40)), $y)
            $order[$n.Id] = $i
            $i++
        }
        $y += $Height + 70
    }

    $edges =
    foreach ($n in $Nodes)
    {
        if (-not ($n.Parent -and $pos.ContainsKey($n.Parent))) { continue }
        $x1 = $pos[$n.Parent][0]
        $y1 = [int]($pos[$n.Parent][1] + $Height / 2)
        $x2 = $pos[$n.Id][0]
        $y2 = [int]($pos[$n.Id][1] - $Height / 2)
        $m = [int](($y1 + $y2) / 2)
        '<path class="e" d="M{0} {1} C{0} {2} {3} {2} {3} {4}"/>' -f $x1, $y1, $m, $x2, $y2
    }
    $boxes =
    foreach ($n in $Nodes)
    {
        $tip   = if ($n.PSObject.Properties['Tip']) { $n.Tip } else { '' }
        $heads = if ($n.PSObject.Properties['Heads']) { $n.Heads } else { 1 }
        New-SvgBox $pos[$n.Id][0] $pos[$n.Id][1] $Width $Height $n.Lines $n.Cls $tip $heads
    }
    New-Svg $pos $Width $Height ((@($edges) + @($boxes)) -join '') $Legend
}

# Функция рисует иерархию центров сертификации. Длинное имя CA переносится на вторую строку, сервер и список
# шаблонов — в подсказке блока
function New-CaSvg
{
    param($Snap)
    if (-not @($Snap.Ca).Count) { return }
    $subjects = @($Snap.Ca | ForEach-Object -MemberName Subject)
    $missing = @($Snap.Ca |
        Where-Object { $_.Subject -ne $_.Issuer -and $subjects -notcontains $_.Issuer } |
        ForEach-Object -MemberName Issuer |
        Select-Object -Unique)

    # Высота блоков одна на всю схему: по самому длинному имени, короткие блоки добираются пустыми строками
    $names = @($Snap.Ca | ForEach-Object { Get-CnName $_.Subject }) + @($missing | ForEach-Object { Get-CnName $_ })
    $rows = 3 + @($names | ForEach-Object { @(Split-SvgText $_ 30).Count } | Measure-Object -Maximum).Maximum

    $nodes =
    foreach ($ca in $Snap.Ca)
    {
        $self = $ca.Subject -eq $ca.Issuer
        $kind = 'корневой, только в AD (офлайн?)'
        if ($ca.Kind -eq 'issuing') { $kind = 'выдающий' }
        if ($ca.Kind -eq 'issuing' -and $self) { $kind = 'корневой, выдаёт сертификаты' }
        $exp = 'до {0}' -f $ca.NotAfter
        if ($ca.Days -lt $CaDays) { $exp = '⚠ до {0}' -f $ca.NotAfter }
        if ($ca.Days -lt 0) { $exp = '⚠ истёк {0}' -f $ca.NotAfter }
        if ($ca.Kind -eq 'issuing') { $exp = '{0} · шаблонов: {1}' -f $exp, $ca.Templates }

        $tip = [System.Collections.Generic.List[string]]::new()
        $tip.Add($ca.Subject)
        if (-not $self) { $tip.Add("Издатель: $($ca.Issuer)") }
        if ($ca.Host) { $tip.Add("Сервер: $($ca.Host)") }
        $tip.Add("Действует до: $($ca.NotAfter)")
        if (@($ca.TplNames).Count) { $tip.Add(('Шаблоны: {0}' -f (@($ca.TplNames) -join ', '))) }

        $name = @(Split-SvgText (Get-CnName $ca.Subject) 30)
        $lines = @($name) + @($kind, (Get-Short $ca.Host 40), $exp | Where-Object { $_ })
        $lines += @('') * ($rows - $lines.Count)
        $cls = if ($ca.Days -lt $CaDays) { 'bad' } elseif ($self) { 'root' } else { '' }
        $parent = if ($self) { $null } else { $ca.Issuer }
        [pscustomobject] `
        @{
            Id     = $ca.Subject
            Parent = $parent
            Lines  = $lines
            Cls    = $cls
            Tip    = $tip -join "`n"
            Heads  = $name.Count
        }
    }

    # Издатели, которых нет в AD: внешний или удалённый корневой CA
    $extNodes =
    foreach ($issuer in $missing)
    {
        $name = @(Split-SvgText (Get-CnName $issuer) 30)
        $lines = @($name) + @('нет в AD')
        $lines += @('') * ($rows - $lines.Count)
        [pscustomobject]@{ Id=$issuer; Parent=$null; Lines=$lines; Cls='ext'; Tip=$issuer; Heads=$name.Count }
    }
    $legend = @('box', 'root', 'корневой CA'), @('box', '', 'выдающий CA'), @('box', 'ext', 'издатель вне AD'), @('box', 'bad', "сертификат истекает за $CaDays дней или истёк")
    New-TreeSvg (@($nodes) + @($extNodes)) 280 (26 + 17 * $rows) $legend
}

# Функция рисует организацию Exchange: DAG и серверы
function New-ExchangeSvg
{
    param($Snap)
    $ex = $Snap.Exchange
    if (-not $ex -or -not @($ex.Servers).Count) { return }

    $orgLines = (Get-Short $ex.Org 28), ('серверов: {0} · баз: {1}' -f @($ex.Servers).Count, $ex.Dbs), "схема: $($ex.Schema)"
    $orgNode = [pscustomobject]@{ Id='org'; Parent=$null; Lines=$orgLines; Cls='root' }
    $dagNodes =
    foreach ($dag in $ex.Dags)
    {
        $n = @($ex.Servers | Where-Object { $_.Dag -eq $dag }).Count
        $lines = (Get-Short $dag 28), 'DAG', "участников: $n"
        [pscustomobject]@{ Id="dag:$dag"; Parent='org'; Lines=$lines; Cls='' }
    }
    $srvNodes =
    foreach ($s in $ex.Servers)
    {
        $parent = if ($s.Dag -and $ex.Dags -contains $s.Dag) { "dag:$($s.Dag)" } else { 'org' }
        $old = Test-OldExchange $s.Version
        $ver = if ($old) { '⚠ {0} без поддержки' -f ($s.Version -split ' · ')[0] } else { $s.Version }
        $cls = if ($old) { 'bad' } else { '' }
        $where = @($s.Roles, $s.Site | Where-Object { $_ }) -join ' · '
        $lines = $s.Name, (Get-Short $ver 32), (Get-Short $where 32)
        $tip = @($s.Fqdn, $s.Version)
        if ($s.Roles) { $tip += "Роли: $($s.Roles)" }
        if ($s.Site) { $tip += "Сайт: $($s.Site)" }
        $tip = @($tip | Where-Object { $_ }) -join "`n"
        [pscustomobject]@{ Id="srv:$($s.Name)"; Parent=$parent; Lines=$lines; Cls=$cls; Tip=$tip }
    }
    $legend = @('box', 'root', 'организация'), @('box', '', 'DAG или сервер'), @('box', 'bad', 'версия без поддержки')
    New-TreeSvg (@($orgNode) + @($dagNodes) + @($srvNodes)) 230 76 $legend
}

#endregion Схемы

#region Отчет

# Функция рисует значения метками; слишком длинный список обрезается до $ListLimit. Значения, подходящие
# под шаблон Dim, бледнеют
function New-Chips
{
    param([object[]]$Items, [string]$Dim)
    $list = @($Items | Where-Object { $_ })
    $chips = [System.Collections.Generic.List[string]]::new()
    foreach ($item in ($list | Select-Object -First $ListLimit))
    {
        $cls = if ($Dim -and $item -match $Dim) { 'chip off' } else { 'chip' }
        $chips.Add(('<span class="{0}">{1}</span>' -f $cls, (Protect-Html $item)))
    }
    if ($list.Count -gt $ListLimit)
    {
        $chips.Add(('<span class="chip more">ещё {0}: полный список в data.json</span>' -f (Format-Num ($list.Count - $ListLimit))))
    }
    $chips -join ''
}

# Функция рисует раскрывающийся список значений с заголовком и числом; пустой список не рисуется
function New-Fold
{
    param([string]$Title, [object[]]$Items)
    $list = @($Items | Where-Object { $_ })
    if (-not $list.Count) { return '' }
    $f = '<details class="fold"><summary>{0} <span>· {1}</span></summary><div class="chips">{2}</div></details>'
    $f -f $Title, (Format-Num $list.Count), (New-Chips $list)
}

# Функция рисует кнопки «развернуть всё / свернуть» для блока
function New-FoldButtons
{
    param([string]$Selector)
    $f = '<span><button class="lnk" data-all="1" data-for="{0}">развернуть всё</button> · <button class="lnk" data-all="0" data-for="{0}">свернуть</button></span>'
    $f -f $Selector
}

# Функция рисует в дереве OU строку контейнера CN=Users или CN=Computers со списком учёток
function New-CnRow
{
    param([string]$Name, [string]$UserCell, [string]$CompCell, [int]$Count, [object[]]$Names)
    $tag = ''
    if ($Count) { $tag = ' <span class="tag warn" title="GPO, привязанные к OU, на эти объекты не действуют">не в OU</span>' }
    $cells = '<span class="nm">{0}{1}</span><span>{2}</span><span>{3}</span><span></span>' -f $Name, $tag, $UserCell, $CompCell
    $list = @($Names | Where-Object { $_ })
    if (-not $list.Count) { return '<div class="row">{0}</div>' -f $cells }
    '<details><summary>{0}</summary><div class="chips">{1}</div></details>' -f $cells, (New-Chips $list)
}

# Функция рисует строку OU и рекурсивно её дочерние OU
function New-OuRow
{
    param($Ou, [hashtable]$Kids, [hashtable]$Total)
    $sum = $Total[$Ou.Dn]
    $children = @()
    if ($Kids.ContainsKey($Ou.Dn)) { $children = @($Kids[$Ou.Dn]) }

    $tags = [System.Collections.Generic.List[string]]::new()
    if ($Ou.Block) { $tags.Add('<span class="tag warn">блок. наследования</span>') }
    if (-not ($sum.U + $sum.C + $sum.G)) { $tags.Add('<span class="tag" title="Нет пользователей, компьютеров и групп; контакты, принтеры и учётки служб не считаются">пусто</span>') }
    $gpo = if ($Ou.Gpo) { $Ou.Gpo } else { '' }
    $tip = Protect-Html ("{0}`nнапрямую: польз. {1}, ПК {2}, групп {3}" -f $Ou.Dn, $Ou.U, $Ou.C, $Ou.G)

    $f = '<span class="nm" title="{0}">{1}{2}</span><span>{3}</span><span>{4}</span><span>{5}</span>'
    $cells = $f -f $tip, (Protect-Html $Ou.Name), ($tags -join ''), (Format-Num $sum.U), (Format-Num $sum.C), $gpo
    if (-not $children.Count) { return '<div class="row">{0}</div>' -f $cells }

    $inner = ($children | Sort-Object -Property Name | ForEach-Object { New-OuRow $_ $Kids $Total }) -join ''
    '<details><summary>{0}</summary><div class="kids">{1}</div></details>' -f $cells, $inner
}

# Функция рисует дерево OU одного домена с итогами по поддеревьям
function New-OuTree
{
    param($Domain)
    $ous = @($Domain.Ous | Where-Object { $_ })
    $kids = @{}
    foreach ($o in $ous)
    {
        if (-not $kids.ContainsKey($o.Parent)) { $kids[$o.Parent] = [System.Collections.Generic.List[object]]::new() }
        $kids[$o.Parent].Add($o)
    }

    # Итоги по поддереву: сначала глубокие OU, потом их родители
    $total = @{}
    foreach ($o in ($ous | Sort-Object -Property { ($_.Dn -split '(?<!\\),').Count } -Descending))
    {
        if (-not $total.ContainsKey($o.Dn)) { $total[$o.Dn] = @{ U=0; C=0; G=0 } }
        if (-not $total.ContainsKey($o.Parent)) { $total[$o.Parent] = @{ U=0; C=0; G=0 } }
        $own = $total[$o.Dn]
        $own.U += $o.U
        $own.C += $o.C
        $own.G += $o.G
        $up = $total[$o.Parent]
        $up.U += $own.U
        $up.C += $own.C
        $up.G += $own.G
    }

    $top = @()
    if ($kids.ContainsKey($Domain.Dn)) { $top = @($kids[$Domain.Dn]) }
    $rows = [System.Collections.Generic.List[string]]::new()
    foreach ($o in ($top | Sort-Object -Property Name))
    {
        $rows.Add((New-OuRow $o $kids $total))
    }

    $rows.Add((New-CnRow 'CN=Users' (Format-Num $Domain.InUsers) '' $Domain.InUsers $Domain.InUNames))
    $rows.Add((New-CnRow 'CN=Computers' '' (Format-Num $Domain.InComps) $Domain.InComps $Domain.InCNames))

    $gpo = if ($Domain.RootGpo) { $Domain.RootGpo } else { '' }
    $f = '<span class="nm"><b>{0}</b> · OU: {1}</span><span>{2}</span><span>{3}</span><span>{4}</span>'
    $summary = $f -f (Protect-Html $Domain.Name), (Format-Num $ous.Count),
        (Format-Num $Domain.Users), (Format-Num $Domain.Comps), $gpo
    $f = '<details class="dom"><summary>{0}</summary><div class="kids">{1}</div></details>'
    $f -f $summary, ($rows -join '')
}

# Функция рисует карточку с таблицей; если в строках есть раскрывающиеся списки — с кнопками «развернуть всё · свернуть»
function New-TableCard
{
    param([string]$Title, [string]$Note, [string[]]$Head, [object[]]$Rows)
    $th = ($Head | ForEach-Object { "<th>$_</th>" }) -join ''
    $body = $Rows -join ''
    $cls = ''
    $buttons = ''
    if ($body -match '<details')
    {
        $script:CardSeq++
        $cls = " tc$script:CardSeq"
        $buttons = New-FoldButtons ".tc$script:CardSeq"
    }
    $f = '<div class="card scroll wide{0}"><div class="head"><b>{1}</b>{2}</div><div class="note">{3}</div><table style="margin-top:8px"><tr>{4}</tr>{5}</table></div>'
    $f -f $cls, $Title, $buttons, $Note, $th, $body
}

# Функция рисует карточку с полосой долей и легендой
function New-StackCard
{
    param([string]$Title, [object[]]$Parts, [int]$Total, [string]$Note, [string]$Class)
    $segments =
    foreach ($p in $Parts)
    {
        if ($p[1] -le 0) { continue }
        '<i style="flex:{0};background:var({1})" title="{2}: {3}"></i>' -f $p[1], $p[2], $p[0], (Format-Num $p[1])
    }
    $legend =
    foreach ($p in $Parts)
    {
        $pct = if ($Total) { [math]::Round(100 * $p[1] / $Total) } else { 0 }
        '<span><em style="background:var({0})"></em>{1} <b>{2}</b> · {3}%</span>' -f $p[2], $p[0], (Format-Num $p[1]), $pct
    }
    # Карточке со сворачиваемыми списками — кнопки «развернуть всё · свернуть»
    $buttons = if ($Class) { New-FoldButtons ".$Class" } else { '' }
    $f = '<div class="card {0}"><div class="head"><span><b>{1}</b> <span class="sub">· всего {2}</span></span>{3}</div><div class="stack">{4}</div><div class="legend">{5}</div>{6}</div>'
    $f -f $Class, $Title, (Format-Num $Total), $buttons, ($segments -join ''), ($legend -join ''), $Note
}

# Функция рисует метки в шапке: режим леса, схема, корзина AD, tombstone
function New-HeaderChips
{
    param($Snap)
    $chips = [System.Collections.Generic.List[string]]::new()
    $hot = @{}
    $chips.Add("Режим леса: $($Snap.ForestMode)")
    $nAll = @($Snap.AllDomains).Count
    $nDom = @($Snap.Domains).Count
    if ($nDom -lt $nAll)
    {
        $domainNames = ($Snap.Domains | ForEach-Object -MemberName Name) -join ', '
        $chips.Add(('В отчёте доменов: {0} из {1} ({2})' -f $nDom, $nAll, $domainNames))
    }
    if ($Snap.SchemaVer)
    {
        $ver = [int]$Snap.SchemaVer
        $os = if ($SchemaOs.ContainsKey($ver)) { ' (Windows Server {0})' -f $SchemaOs[$ver] } else { '' }
        $chips.Add("Схема: $ver$os")
    }
    if ($Snap.RecycleBin -eq $true) { $chips.Add('Корзина AD: включена') }
    if ($Snap.RecycleBin -eq $false)
    {
        $chips.Add('Корзина AD: выключена')
        $hot['Корзина AD: выключена'] = $true
    }
    $tombstone = 'Tombstone: 60 дн. (по умолчанию)'
    if ($Snap.Tombstone) { $tombstone = "Tombstone: $($Snap.Tombstone) дн." }
    if ($Snap.Tombstone -eq -1) { $tombstone = 'Tombstone: не прочитан' }
    $chips.Add($tombstone)

    $checked = [datetime]$OsChecked
    if ($checked.AddYears(1) -lt (Get-Date))
    {
        $old = 'Сроки поддержки ОС сверены {0}: метки «без поддержки» могли устареть' -f $checked.ToString('dd.MM.yyyy')
        $chips.Add($old)
        $hot[$old] = $true
    }

    $html =
    foreach ($chip in $chips)
    {
        $cls = if ($hot.ContainsKey($chip)) { 'chip hot' } else { 'chip' }
        '<span class="{0}">{1}</span>' -f $cls, (Protect-Html $chip)
    }
    $html -join ''
}

# Функция рисует плитки с главными числами; плитка ведёт к своему разделу, если он есть в отчёте
function New-KpiTiles
{
    param($Snap, [string[]]$Present)
    $u = $Snap.Users
    $c = $Snap.Comps
    $ouAll = Get-Sum @($Snap.Domains | ForEach-Object { @($_.Ous | Where-Object { $_ }).Count })
    $problems = @($Snap.Down).Count + @($Snap.Fail.Keys).Count

    $tiles =
    @(
        @('Домены', @($Snap.Domains).Count, 'domains'),
        @('Доверия', @(Get-ExternalTrust $Snap).Count, 'trusts'),
        @('Контроллеры', @($Snap.DCs).Count, 'dcs'),
        @('Сайты', @($Snap.Sites).Count, 'sites'),
        @('Подсети', @($Snap.Subnets).Count, 'sites'),
        @('OU', $ouAll, 'ous'),
        @('Пользователи', ($u.Active + $u.Stale + $u.Disabled), 'accounts'),
        @('Компьютеры', ($c.Active + $c.Stale + $c.Disabled), 'accounts'),
        @('Группы', $Snap.Groups, 'accounts'),
        @('GPO', $Snap.GPO, 'gpo'),
        @('DC с проблемами', $problems, 'dcs')
    )
    $html =
    foreach ($tile in $tiles)
    {
        $cls = if ($tile[0] -eq 'DC с проблемами' -and $tile[1]) { ' warn' } else { '' }
        $num = Format-Num $tile[1]
        if ($Present -notcontains $tile[2]) { '<div class="card kpi{0}"><b>{1}</b><span>{2}</span></div>' -f $cls, $num, $tile[0] }
        else { '<a class="card kpi{0}" href="#{1}"><b>{2}</b><span>{3}</span></a>' -f $cls, $tile[2], $num, $tile[0] }
    }
    $html -join ''
}

# Функция проверяет снимок и рисует карточку «Требует внимания»
function New-IssueCard
{
    param($Snap, [hashtable]$OffNet)
    $issues = [System.Collections.Generic.List[object]]::new()
    $state = @{ Checks=0 }
    $check =
    {
        param([string]$Level, [string]$Text, $Items, $Count)
        $state.Checks++
        $list = @($Items | Where-Object { $_ })
        if (-not $list.Count) { return }
        if ($null -eq $Count) { $Count = $list.Count }
        $issues.Add([pscustomobject]@{ Lvl=$Level; Text=$Text; Items=$list; Count=$Count })
    }

    $failed = @($Snap.Fail.Keys | Sort-Object | ForEach-Object { '{0} ({1})' -f $_, $Snap.Fail[$_] })
    $oldDcs = @($Snap.DCs | Where-Object { Test-OldOs $_.OS } | ForEach-Object { '{0}: {1}' -f $_.Name, $_.OS })
    $oldCa = @($Snap.Ca | Where-Object { $_.Days -lt $CaDays } | ForEach-Object { '{0} ({1})' -f $_.Name, $_.NotAfter })
    & $check 'bad' 'Домены не прочитаны: в отчёте и итогах их нет' $Snap.Skipped
    & $check 'bad' 'Контроллеры недоступны' $Snap.Down
    & $check 'bad' 'Ошибки репликации' $failed
    & $check 'warn' 'Репликация не прочитана: DC отвечает, но RPC закрыт или не хватает прав' $Snap.NoRepl
    & $check 'bad' 'IP контроллера вне подсетей его сайта' @($OffNet.Keys | Sort-Object)
    & $check 'bad' 'DC на ОС без поддержки' $oldDcs
    & $check 'bad' "Сертификат CA истёк или истекает за $CaDays дней" $oldCa
    if ($Snap.Exchange)
    {
        $oldEx = @($Snap.Exchange.Servers |
            Where-Object { Test-OldExchange $_.Version } |
            ForEach-Object { '{0}: {1}' -f $_.Name, ($_.Version -split ' · ')[0] })
        & $check 'bad' 'Exchange без поддержки' $oldEx
    }

    $noBin = @(if ($Snap.RecycleBin -eq $false) { $Snap.Forest })
    & $check 'warn' 'Корзина AD выключена' $noBin

    $oldKrb = @($Snap.Domains | Where-Object { $_.Krbtgt -gt $KrbtgtDays } | ForEach-Object { '{0} ({1} дн.)' -f $_.Name, $_.Krbtgt })
    & $check 'warn' "Пароль krbtgt не меняли дольше $KrbtgtDays дней" $oldKrb
    $weakSid = @(Get-ExternalTrust $Snap | Where-Object { $_.Forest -and $_.SidHistory } | ForEach-Object { '{0} → {1}' -f $_.From, $_.To })
    & $check 'warn' 'Лесные доверия с разрешённой SID History: SID-фильтрация ослаблена' $weakSid

    $osOld =
    foreach ($os in ($Snap.OsHosts.Keys | Where-Object { Test-OldOs $_ } | Sort-Object))
    {
        foreach ($pc in $Snap.OsHosts[$os])
        {
            '{0} ({1})' -f $pc, $os
        }
    }
    & $check 'warn' 'Компьютеры на ОС без поддержки' $osOld

    $inCn = @($Snap.Domains | ForEach-Object { @($_.InUNames) + @($_.InCNames) })
    & $check 'warn' 'Учётки в CN=Users и CN=Computers: GPO с OU на них не действуют' $inCn

    $noSite = @($Snap.Subnets | Where-Object { -not $_.Site } | ForEach-Object -MemberName Name)
    $noNets = @($Snap.Sites | Where-Object { -not @($_.Subnets).Count } | ForEach-Object -MemberName Name)
    & $check 'warn' 'Подсети без сайта' $noSite
    & $check 'warn' 'Сайты без подсетей' $noNets
    if (@($Snap.Sites).Count -gt 1)
    {
        $linkedSites = @($Snap.Links | ForEach-Object { $_.Sites })
        $lonely = @($Snap.Sites | Where-Object { $linkedSites -notcontains $_.Name } | ForEach-Object -MemberName Name)
        & $check 'warn' 'Сайты без связей сайтов' $lonely
    }

    $blocked =
    foreach ($d in $Snap.Domains)
    {
        foreach ($o in @($d.Ous | Where-Object { $_ -and $_.Block }))
        {
            '{0}/{1}' -f $d.Name, (ConvertTo-OuPath $o.Dn)
        }
    }
    & $check 'info' 'OU с блокировкой наследования GPO' $blocked

    $empty =
    foreach ($d in $Snap.Domains)
    {
        $ous = @($d.Ous | Where-Object { $_ })
        if (-not $ous.Count -or -not $d.Dn) { continue }
        $has = @{}
        foreach ($o in ($ous | Sort-Object -Property { ($_.Dn -split '(?<!\\),').Count } -Descending))
        {
            if ($o.U + $o.C + $o.G -or $has.ContainsKey($o.Dn))
            {
                $has[$o.Dn] = $true
                $has[$o.Parent] = $true
            }
        }

        # Только верхние из пустых веток, без их пустых потомков
        foreach ($o in $ous)
        {
            if ($has.ContainsKey($o.Dn)) { continue }
            if ($o.Parent -eq $d.Dn -or $has.ContainsKey($o.Parent)) { '{0}/{1}' -f $d.Name, (ConvertTo-OuPath $o.Dn) }
        }
    }
    & $check 'info' 'Пустые OU: нет пользователей, компьютеров и групп (контакты и учётки служб не считаются)' $empty

    $unlinked =
    foreach ($d in $Snap.Domains)
    {
        foreach ($gpo in @($d.Unlinked | Where-Object { $_ }))
        {
            '{0}: {1}' -f $d.Name, $gpo
        }
    }
    & $check 'info' 'GPO без ссылок' $unlinked

    $noSettings =
    foreach ($d in $Snap.Domains)
    {
        foreach ($gpo in @($d.Gpos | Where-Object { $_ -and -not $_.Version }))
        {
            '{0}: {1}' -f $d.Name, $gpo.Name
        }
    }
    & $check 'info' 'GPO без настроек' $noSettings

    $gpoOff =
    foreach ($d in $Snap.Domains)
    {
        foreach ($gpo in @($d.Gpos | Where-Object { $_ -and $_.Status -eq 3 }))
        {
            '{0}: {1}' -f $d.Name, $gpo.Name
        }
    }
    & $check 'info' 'GPO отключены полностью' $gpoOff

    $rank = @{ bad=0; warn=1; info=2 }
    $rows =
    foreach ($x in ($issues | Sort-Object -Property { $rank[$_.Lvl] }))
    {
        $preview = Protect-Html (Get-Short ($x.Items -join ', ') 160)
        $f = '<details class="{0}"><summary><em></em><span>{1}</span><b>{2}</b><small>{3}</small></summary><div class="chips">{4}</div></details>'
        $f -f $x.Lvl, (Protect-Html $x.Text), (Format-Num $x.Count), $preview, (New-Chips $x.Items)
    }
    # Две независимые колонки: раскрытая строка растёт вниз в своей колонке и не перескакивает в соседнюю
    $rows = @($rows)
    $half = [math]::Ceiling($rows.Count / 2)
    $columns = '<div>{0}</div><div>{1}</div>' -f ($rows[0..($half - 1)] -join ''), (@($rows | Select-Object -Skip $half) -join '')
    if (-not $rows.Count) { $columns = '<div class="ok">Замечаний нет.</div>' }

    # Фильтр по уровню: кнопка «Все» и по кнопке на каждый уровень, у которого есть замечания
    $levels = @(@('bad', 'важно'), @('warn', 'стоит проверить'), @('info', 'к сведению'))
    $filter =
    foreach ($lvl in $levels)
    {
        $n = @($issues | Where-Object { $_.Lvl -eq $lvl[0] }).Count
        if ($n) { '<button class="{0}" data-lvl="{0}"><em></em>{1} · {2}</button>' -f $lvl[0], $lvl[1], $n }
    }
    $all = '<button class="on" data-lvl="">все · {0}</button>' -f $issues.Count
    $note = 'Проверок: {0}. Нажмите на строку, чтобы открыть весь список.' -f $state.Checks
    $f = '<div class="card"><div class="head"><div class="lvls">{0}{1}</div>{2}</div><div class="note">{3}</div><div class="iss">{4}</div></div>'
    $f -f $all, ($filter -join ''), (New-FoldButtons '.iss'), $note, $columns
}

# Функция рисует карточки схем, пропуская пустые
function New-DiagramCards
{
    param($Snap)
    $forestSvg   = [string](New-ForestSvg $Snap)
    $sitesSvg    = [string](New-SitesSvg $Snap)
    $replSvg     = [string](New-ReplSvg $Snap)
    $caSvg       = [string](New-CaSvg $Snap)
    $exchangeSvg = [string](New-ExchangeSvg $Snap)

    $diagrams =
    @(
        @('Лес и доверия', 'Домены леса по деревьям и доверия с другими лесами и доменами. Наведите на линию для подробностей.', $forestSvg),
        @('Сайты и связи', 'В центре — главный сайт, ветки — регионы. На линиях: стоимость и интервал, если они отличаются от обычных. Наведите на сайт для списка подсетей.', $sitesSvg),
        @('Репликация', 'Сайты по веткам связей и DC в них. Наведите на линию между сайтами для списка соединений.', $replSvg),
        @('Центр сертификации', "Иерархия CA из AD, шаблонов сертификатов в AD: $($Snap.Templates). Наведите на CA для сервера и списка шаблонов.", $caSvg),
        @('Exchange', 'Организация, DAG и серверы с ролями и сайтом. Без поддержки — все версии, кроме Exchange SE.', $exchangeSvg)
    )
    $html =
    foreach ($dia in $diagrams)
    {
        if (-not $dia[2]) { continue }
        $f = '<figure class="dia card"><div>{0}</div><figcaption>{1}<span>{2}</span></figcaption></figure>'
        $f -f $dia[2], $dia[0], $dia[1]
    }
    $html -join ''
}

# Функция рисует таблицу доменов с политиками паролей
function New-DomainCard
{
    param($Snap)
    $rows =
    foreach ($d in ($Snap.Domains | Sort-Object -Property Name))
    {
        $level = $d.Mode -replace '^Windows(.+?)Domain$', '$1'
        $nUnlinked = @($d.Unlinked | Where-Object { $_ }).Count
        $gpo = "$($d.Gpo)"
        if ($nUnlinked) { $gpo = '{0}<small><a href="#gpo">{1} без ссылок</a></small>' -f $d.Gpo, $nUnlinked }

        $len = '—'
        if ($null -ne $d.MinLen) { $len = $d.MinLen }
        $lock = '—'
        if ($null -ne $d.Lockout) { $lock = 'нет' }
        if ($d.Lockout) { $lock = "после $($d.Lockout)" }
        $krb = '—'
        if ($null -ne $d.Krbtgt) { $krb = "$($d.Krbtgt) дн." }
        if ($d.Krbtgt -gt $KrbtgtDays) { $krb = '<span class="tag warn">{0} дн.</span>' -f $d.Krbtgt }
        $maq = '—'
        if ($null -ne $d.Maq) { $maq = $d.Maq }

        $cells =
            ('<b>{0}</b><small>{1}</small>' -f (Protect-Html $d.Name), (Protect-Html $d.NetBIOS)), $level,
            $d.DCs, (Format-Num $d.Users), (Format-Num $d.Comps), (Format-Num @($d.Ous | Where-Object { $_ }).Count),
            $gpo, $len, $lock, $krb, $maq
        $f = '<tr><td>{0}</td><td>{1}</td><td class="n">{2}</td><td class="n">{3}</td><td class="n">{4}</td><td class="n">{5}</td><td class="n">{6}</td><td class="n">{7}</td><td class="n">{8}</td><td class="n">{9}</td><td class="n">{10}</td></tr>'
        $f -f $cells
    }
    $maqTip = 'ms-DS-MachineAccountQuota: сколько ПК может ввести в домен обычный пользователь'
    @"
<div class="card scroll"><table><tr><th>Домен</th><th>Уровень</th><th class="n">DC</th><th class="n">Польз.</th><th class="n">ПК</th><th class="n">OU</th><th class="n">GPO</th><th class="n">Мин. длина пароля</th><th class="n">Блокировка</th><th class="n">Пароль krbtgt</th><th class="n" title="$maqTip">Квота ввода ПК</th></tr>$($rows -join '')</table></div>
"@
}

# Функция рисует таблицу доверий с внешними лесами и доменами
function New-TrustCard
{
    param($Snap)
    $ext = @(Get-ExternalTrust $Snap)
    if (-not $ext.Count) { return '' }

    $dir = @{ Outbound='исходящее →'; Inbound='входящее ←'; BiDirectional='двустороннее ⇄' }
    $rows =
    foreach ($t in ($ext | Sort-Object -Property From, To))
    {
        $kind = if ($t.Forest) { 'Лес' } elseif ($t.Type -eq 'MIT') { 'Kerberos realm' } else { 'Внешнее' }
        $auth = if ($t.Selective) { 'выборочная' } else { 'общая' }

        # У внешнего доверия фильтрацию включает карантин (бит 0x4), у лесного она включена всегда, а бит 0x40
        # (netdom /enablesidhistory) пропускает SID History из того леса. У Kerberos realm SID нет
        $sid = 'выключена'
        if ($t.Quarantine) { $sid = 'включена' }
        if ($t.Forest) { $sid = 'включена' }
        if ($t.Forest -and $t.SidHistory) { $sid = '<span class="tag warn">ослаблена: SID History разрешена</span>' }
        if ($t.Type -eq 'MIT') { $sid = '' }
        $way = if ($dir.ContainsKey($t.Direction)) { $dir[$t.Direction] } else { $t.Direction }

        $f = '<tr><td>{0}</td><td><b>{1}</b></td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td></tr>'
        $f -f (Protect-Html $t.From), (Protect-Html $t.To), $kind, $way, $auth, $sid
    }
    @"
<div class="card scroll tall"><table><tr><th>Откуда</th><th>Куда</th><th>Тип</th><th>Направление</th><th>Проверка подлинности</th><th>SID-фильтрация</th></tr>$($rows -join '')</table></div>
"@
}

# Функция рисует таблицу контроллеров домена с ролями и состоянием
function New-DcCard
{
    param($Snap, [hashtable]$OffNet)
    $roles = @{}
    $addRole =
    {
        param([string]$HostName, [string]$Role)
        if (-not $HostName) { return }
        $key = $HostName.ToLower()
        if (-not $roles.ContainsKey($key)) { $roles[$key] = [System.Collections.Generic.List[string]]::new() }
        $roles[$key].Add($Role)
    }
    & $addRole $Snap.Schema 'Schema'
    & $addRole $Snap.Naming 'Naming'
    foreach ($d in $Snap.Domains)
    {
        & $addRole $d.PDC 'PDC'
        & $addRole $d.RID 'RID'
        & $addRole $d.Infra 'Infra'
    }

    $rows =
    foreach ($dc in ($Snap.DCs | Sort-Object -Property Domain, Site, Name))
    {
        $tags = [System.Collections.Generic.List[string]]::new()
        foreach ($role in $roles["$($dc.Name)".ToLower()])
        {
            $tags.Add(('<span class="tag role">{0}</span>' -f $role))
        }
        if ($dc.GC) { $tags.Add('<span class="tag">GC</span>') }
        if ($dc.RODC) { $tags.Add('<span class="tag">RODC</span>') }
        if ($Snap.Down -contains $dc.Name)
        {
            $tags.Add('<span class="tag bad">недоступен</span>')
        }
        elseif ($Snap.Fail[$dc.Name])
        {
            $tags.Add(('<span class="tag bad">ошибок репликации: {0}</span>' -f $Snap.Fail[$dc.Name]))
        }
        if ($Snap.NoRepl -contains $dc.Name) { $tags.Add('<span class="tag warn">репликация не прочитана</span>') }
        if ($OffNet.ContainsKey($dc.Name)) { $tags.Add('<span class="tag bad">IP вне подсетей сайта</span>') }

        $os = Protect-Html $dc.OS
        if (Test-OldOs $dc.OS) { $os = '{0}<span class="flag">⚠</span>' -f $os }
        $os += Get-OsSoonTag $dc.OS
        $f = '<tr><td><b title="{6}">{0}</b></td><td>{1}</td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td></tr>'
        $f -f (Protect-Html $dc.Short), (Protect-Html $dc.Domain), (Protect-Html $dc.Site), $os, $dc.IP, ($tags -join ''), (Protect-Html $dc.Name)
    }

    # Длинный список прокручивается внутри карточки
    $cls = if (@($Snap.DCs).Count -gt 15) { 'card scroll tall' } else { 'card scroll' }
    @"
<div class="$cls"><table><tr><th>Имя</th><th>Домен</th><th>Сайт</th><th>ОС</th><th>IPv4</th><th>Роли и состояние</th></tr>$($rows -join '')</table></div>
"@
}

# Функция рисует подсети по сайтам: сетка сайтов, каждый раскрывается в свои подсети
function New-NetCard
{
    param($Snap)
    if (-not @($Snap.Subnets).Count) { return '' }

    # Подсети без сайта идут первыми
    $groups = @($Snap.Subnets | Group-Object -Property Site | Sort-Object -Property @{ e={[bool]$_.Name} }, Name)
    $list =
    foreach ($g in $groups)
    {
        $title = if ($g.Name) { Protect-Html $g.Name } else { '<span class="hot">⚠ без сайта</span>' }
        New-Fold $title @($g.Group | ForEach-Object -MemberName Name | Sort-Object)
    }
    $head = '<b>Подсети по сайтам</b> <span class="sub">· сайтов {0}, подсетей {1}</span>' -f $groups.Count, (Format-Num @($Snap.Subnets).Count)
    $f = '<div class="card"><div class="head"><span>{0}</span>{1}</div><div class="nets">{2}</div></div>'
    $f -f $head, (New-FoldButtons '.nets'), ($list -join '')
}

# Функция рисует размещение разделов приложений по DC
function New-PartitionCard
{
    param($Snap)
    if (-not @($Snap.Partitions).Count) { return '' }

    # Если в отчёте не все домены, реплики считаются только на DC из отчёта, а зоны чужих доменов не показываются
    $domainNames = @($Snap.Domains | ForEach-Object -MemberName Name)
    $partial = $domainNames.Count -lt @($Snap.AllDomains).Count
    $known = @($Snap.DCs | ForEach-Object -MemberName Name)

    $rows =
    foreach ($pt in ($Snap.Partitions | Sort-Object -Property Name))
    {
        $have = @($pt.Replicas)
        if ($partial) { $have = @($have | Where-Object { $known -contains $_ }) }
        $want = $have
        if ($pt.Name -match '^ForestDnsZones\.') { $want = $known }
        if ($pt.Name -match '^DomainDnsZones\.(.+)$')
        {
            $zoneDomain = $Matches[1]
            if ($domainNames -notcontains $zoneDomain) { continue }
            $want = $Snap.DCs | Where-Object { $_.Domain -eq $zoneDomain } | ForEach-Object -MemberName Name
        }
        $want = @($want)
        if (-not $want.Count -and -not $have.Count) { continue }
        $miss = @($want | Where-Object { $have -notcontains $_ })
        $w = [math]::Round(100 * @($have | Where-Object { $want -contains $_ }).Count / [math]::Max(1, $want.Count))

        $note = ''
        if ($miss.Count) { $note = New-Fold 'нет на DC' $miss }
        $name = (Protect-Html $pt.Name) -replace '\.', '.<wbr>'
        $f = '<span title="{0}">{1}{2}</span><div class="t"><i style="width:{3}%"></i></div><span class="n">{4} / {5}</span>'
        $f -f (Protect-Html ($have -join ', ')), $name, $note, $w, $have.Count, $want.Count
    }
    if (-not @($rows).Count) { return '' }
    $note = 'Реплик на DC: сколько есть из ожидаемых. DNS-разделы хранятся только на DC с ролью DNS, поэтому «нет на» обычно значит DC без DNS.'
    $f = '<div class="card partc"><div class="head"><b>Разделы приложений</b>{0}</div><div class="note">{1}</div><div class="bars" style="margin-top:12px">{2}</div></div>'
    $f -f (New-FoldButtons '.partc'), $note, ($rows -join '')
}

# Функция рисует дерево OU всех доменов
function New-OuCard
{
    param($Snap)
    $domains = @($Snap.Domains | Where-Object { $_.Dn } | Sort-Object -Property Name)
    if (-not $domains.Count) { return '' }

    # Небольшой лес открыт сразу, большой — свёрнут до доменов
    $trees = ($domains | ForEach-Object { New-OuTree $_ }) -join ''
    $note = 'Числа по всему поддереву, наведите на OU для DN и прямых объектов. Метки: блокировка наследования GPO, пустые OU, учётки вне OU.'
    $head = '<div class="hd"><span>OU</span><span>Пользователи</span><span>ПК</span><span>GPO</span></div>'
    $f = '<div class="card"><div class="head"><span class="note" style="margin:0">{0}</span>{1}</div><div class="ou tree">{2}{3}</div></div>'
    $f -f $note, (New-FoldButtons '.ou.tree'), $head, $trees
}

# Функция рисует групповые политики доменов: состояние, дату изменения и где привязаны
function New-GpoCard
{
    param($Snap)
    $domains = @($Snap.Domains | Where-Object { @($_.Gpos).Count } | Sort-Object -Property Name)
    if (-not $domains.Count) { return '' }

    $status = @{ 0='вся'; 1='только компьютер'; 2='только пользователь'; 3='<span class="hot">отключена</span>' }
    $trees =
    foreach ($d in $domains)
    {
        $rows =
        foreach ($gpo in $d.Gpos)
        {
            $links = @($gpo.Links)
            $tags = [System.Collections.Generic.List[string]]::new()
            if (-not $links.Count) { $tags.Add('<span class="tag warn">без ссылок</span>') }
            if (-not $gpo.Version) { $tags.Add('<span class="tag">без настроек</span>') }
            $state = if ($status.ContainsKey($gpo.Status)) { $status[$gpo.Status] } else { $gpo.Status }

            $name = Protect-Html $gpo.Name
            $f = '<span class="nm" title="{0}">{0}{1}</span><span>{2}</span><span>{3}</span><span>{4}</span>'
            $cells = $f -f $name, ($tags -join ''), $state, $gpo.Changed, $links.Count
            if ($links.Count)
            {
                '<details><summary>{0}</summary><div class="chips">{1}</div></details>' -f $cells, (New-Chips $links)
            }
            else
            {
                '<div class="row">{0}</div>' -f $cells
            }
        }

        $unlinked = @($d.Gpos | Where-Object { -not @($_.Links).Count }).Count
        $f = '<span class="nm"><b>{0}</b> · GPO: {1}, без ссылок: {2}</span><span></span><span></span><span></span>'
        $summary = $f -f (Protect-Html $d.Name), @($d.Gpos).Count, $unlinked
        '<details class="dom"><summary>{0}</summary><div class="kids">{1}</div></details>' -f $summary, ($rows -join '')
    }
    $note = 'Нажмите на политику, чтобы увидеть, где она привязана: сайты, домены и OU.'
    $head = '<div class="hd"><span>GPO</span><span>Действует</span><span>Изменена</span><span>Ссылок</span></div>'
    $f = '<div class="card"><div class="head"><span class="note" style="margin:0">{0}</span>{1}</div><div class="ou gpo">{2}{3}</div></div>'
    $f -f $note, (New-FoldButtons '.gpo'), $head, ($trees -join '')
}

# Функция рисует карточки пользователей и компьютеров со списками за каждым числом
function New-AccountCards
{
    param($Snap)
    $u = $Snap.Users
    $c = $Snap.Comps
    $lists = $Snap.Lists
    $stale = "Нет входа $StaleDays+ дней"
    $uParts = @('Активные', $u.Active, '--s1'), @($stale, $u.Stale, '--s2'), @('Отключены', $u.Disabled, '--mute')
    $cParts = @('Активные', $c.Active, '--s1'), @($stale, $c.Stale, '--s2'), @('Отключены', $c.Disabled, '--mute')

    $uFolds =
    @(
        (New-Fold $stale $lists.UsersStale)
        (New-Fold 'Отключены' $lists.UsersDisabled)
        (New-Fold 'Пароль не истекает (включённые)' $lists.UsersNoExpire)
    ) -join ''
    $cFolds =
    @(
        (New-Fold $stale $lists.CompsStale)
        (New-Fold 'Отключены' $lists.CompsDisabled)
    ) -join ''

    $uCard = New-StackCard 'Пользователи' $uParts ($u.Active + $u.Stale + $u.Disabled) ('<div class="folds">{0}</div>' -f $uFolds) 'usrc'
    $cCard = New-StackCard 'Компьютеры' $cParts ($c.Active + $c.Stale + $c.Disabled) ('<div class="folds">{0}</div>' -f $cFolds) 'cmpc'
    '<div class="two">{0}{1}</div>' -f $uCard, $cCard
}

# Функция рисует ОС включённых компьютеров: строка с полосой раскрывается в список компьютеров
function New-OsCard
{
    param($Snap)
    $osTop = @($Snap.OS.GetEnumerator() | Sort-Object -Property Value -Descending)
    if (-not $osTop.Count) { return '' }
    $osMax = [math]::Max(1, $osTop[0].Value)

    $rows =
    foreach ($o in $osTop)
    {
        $name = Protect-Html $o.Key
        $isOld = Test-OldOs $o.Key
        $flag = if ($isOld) { '<span class="tag warn">без поддержки</span>' } else { Get-OsSoonTag $o.Key }
        $cls = if ($isOld) { 't old' } else { 't' }
        $w = [math]::Max(1, [math]::Round(100 * $o.Value / $osMax))
        $f = '<span class="nm" title="{0}">{0}{1}</span><span class="{2}"><i style="width:{3}%"></i></span><span>{4}</span>'
        $cells = $f -f $name, $flag, $cls, $w, (Format-Num $o.Value)

        $names = @()
        if ($Snap.OsHosts.ContainsKey($o.Key)) { $names = @($Snap.OsHosts[$o.Key] | Sort-Object) }
        if ($names.Count) { '<details><summary>{0}</summary><div class="chips">{1}</div></details>' -f $cells, (New-Chips $names) }
        else { '<div class="row">{0}</div>' -f $cells }
    }
    # Над списком сводка: сколько ОС и сколько из них без поддержки
    $old = @($osTop | Where-Object { Test-OldOs $_.Key })
    $oldCount = Get-Sum @($old | ForEach-Object -MemberName Value)
    $info = if ($old.Count) { ' · без поддержки: {0} ОС, {1} ПК' -f $old.Count, (Format-Num $oldCount) } else { '' }
    $summary = 'Всего ОС: {0}{1}' -f $osTop.Count, $info
    $f = '<div class="card osc"><div class="head"><b>ОС включённых компьютеров</b>{0}</div><div class="note">{1}. Нажмите на ОС, чтобы увидеть компьютеры.</div><div class="ou os">{2}</div></div>'
    $f -f (New-FoldButtons '.osc'), $summary, ($rows -join '')
}

# Функция рисует привилегированные группы по доменам: строка группы раскрывается в участников
function New-PrivCard
{
    param($Snap)
    $domains = @($Snap.Priv | ForEach-Object -MemberName Domain | Select-Object -Unique)
    if (-not $domains.Count) { return '' }
    $offMark = ' · отключена'

    $rows =
    foreach ($groupName in $PrivOrder)
    {
        $groups = @($Snap.Priv | Where-Object { $_.Group -eq $groupName })
        if (-not $groups.Count) { continue }
        $cells =
        foreach ($domainName in $domains)
        {
            $g = $groups | Where-Object { $_.Domain -eq $domainName } | Select-Object -First 1
            if (-not $g) { '<span></span>' }
            elseif ($g.Count -lt 0) { '<span title="Участники не прочитаны">—</span>' }
            else
            {
                $off = @($g.Members | Where-Object { $_ -match $offMark }).Count
                if ($off) { '<span title="Не считая отключённых: {0}">{1}</span>' -f $off, ($g.Count - $off) }
                else { '<span>{0}</span>' -f $g.Count }
            }
        }

        # Отключённые учётки не считаются и идут в конце списка бледными
        $members = @($groups |
            ForEach-Object { @($_.Members | Where-Object { $_ }) } |
            Sort-Object -Property { $_ -match $offMark }, { $_ })
        $summary = '<span class="nm" title="{0}">{0}</span>{1}' -f $groupName, ($cells -join '')
        if (-not $members.Count)
        {
            '<div class="row">{0}</div>' -f $summary
            continue
        }
        '<details><summary>{0}</summary><div class="chips">{1}</div></details>' -f $summary, (New-Chips $members $offMark)
    }
    $head = ($domains | ForEach-Object { '<span title="{0}">{0}</span>' -f (Protect-Html $_) }) -join ''
    $cols = 'repeat({0}, minmax(44px, 64px))' -f $domains.Count

    # Один человек может прийти в группы разными путями: хвост « · через …» при подсчёте отбрасывается
    $total = @($Snap.Priv |
        Where-Object { $_.Count -gt 0 } |
        ForEach-Object { @($_.Members | Where-Object { $_ -and $_ -notmatch $offMark }) } |
        ForEach-Object { $_ -replace ' · .*$' } |
        Select-Object -Unique).Count
    $note = 'Групп: {0}, доменов: {1}, разных участников: {2}. Числа — с учётом вложенности, без отключённых учёток. Нажмите на группу, чтобы увидеть состав.' -f @($rows).Count, $domains.Count, $total
    $f = '<div class="card privc"><div class="head"><b>Привилегированные группы</b>{0}</div><div class="note">{1}</div><div class="ou priv" style="--cols:{2}"><div class="hd"><span>Группа</span>{3}</div>{4}</div></div>'
    $f -f (New-FoldButtons '.privc'), $note, $cols, $head, ($rows -join '')
}

# Функция рисует карточки сервисов, опубликованных в AD: SCCM и DHCP. У CA и Exchange вместо таблиц — схемы
function New-ServiceCards
{
    param($Snap)
    $cards = [System.Collections.Generic.List[string]]::new()

    if (@($Snap.Sccm).Count)
    {
        $rows =
        foreach ($mp in ($Snap.Sccm | Sort-Object -Property Code, Host))
        {
            $f = '<tr><td><b>{0}</b></td><td>{1}</td><td>{2}</td><td>{3}</td></tr>'
            $f -f (Protect-Html $mp.Code), (Protect-Html $mp.Host), (Protect-Html $mp.Version), (Protect-Html $mp.Domain)
        }
        $note = 'Точки управления (MP), опубликованные в AD'
        $cards.Add((New-TableCard 'Configuration Manager' $note @('Сайт', 'Точка управления', 'Версия', 'Домен') $rows))
    }

    if (@($Snap.Dhcp).Count)
    {
        $dcNames = @($Snap.DCs | ForEach-Object { "$($_.Name)".ToLower() })
        $onDc = 0
        $chips =
        foreach ($server in $Snap.Dhcp)
        {
            $tag = ''
            if ($dcNames -contains "$server".ToLower())
            {
                $tag = ' <span class="tag">DC</span>'
                $onDc++
            }
            '<span class="chip">{0}{1}</span>' -f (Protect-Html $server), $tag
        }

        # Легенда метки DC нужна, только если такие серверы есть
        $hint = if ($onDc) { " На контроллерах домена: $onDc (метка DC)." } else { '' }
        $f = '<div class="card"><b>DHCP</b><div class="note">Авторизовано в AD: {0}.{1}</div><div class="chips">{2}</div></div>'
        $cards.Add(($f -f @($Snap.Dhcp).Count, $hint, ($chips -join '')))
    }

    if (-not $cards.Count) { return '' }
    '<div class="svc">{0}</div>' -f ($cards -join '')
}

# Функция собирает всю страницу отчёта: панель переходов и разделы
function New-SummaryHtml
{
    param($Snap)
    $offNet   = Get-OffNetDc $Snap
    $forest   = Protect-Html $Snap.Forest
    $date     = Get-Date -Format 'dd.MM.yyyy HH:mm:ss'
    $chips    = New-HeaderChips $Snap
    $issues   = [string](New-IssueCard $Snap $offNet)
    $diagrams = '<div class="dias">{0}</div>' -f (New-DiagramCards $Snap)
    $domains  = [string](New-DomainCard $Snap)
    $trusts   = [string](New-TrustCard $Snap)
    $dcs      = [string](New-DcCard $Snap $offNet)
    $ous      = [string](New-OuCard $Snap)
    $gpo      = [string](New-GpoCard $Snap)
    $services = [string](New-ServiceCards $Snap)

    $nets  = [string](New-NetCard $Snap)
    $parts = [string](New-PartitionCard $Snap)
    $sites = ''
    if ($nets -or $parts) { $sites = '{0}<div style="margin-top:12px">{1}</div>' -f $nets, $parts }
    $accounts = '{0}<div class="two" style="margin-top:12px">{1}{2}</div>' -f (New-AccountCards $Snap), (New-OsCard $Snap), (New-PrivCard $Snap)

    # Плитки идут одним рядом, а на среднем экране — двумя рядами поровну, без одиночного хвоста
    $present =
    foreach ($pair in @('domains', $domains), @('trusts', $trusts), @('dcs', $dcs), @('sites', $sites),
        @('ous', $ous), @('gpo', $gpo), @('accounts', $accounts))
    {
        if ($pair[1]) { $pair[0] }
    }
    $tiles = [string](New-KpiTiles $Snap $present)
    $count = ([regex]::Matches($tiles, 'class="card kpi')).Count
    $half  = [math]::Ceiling($count / 2)
    $kpi   = '<div class="grid kpis" style="--n:{0};--h:{1}">{2}</div>' -f $count, $half, $tiles

    # Раздел: якорь, подпись на панели, заголовок, содержимое; пустые разделы пропускаются
    $sections =
    @(
        @('summary', 'Коротко', 'Коротко', $kpi),
        @('issues', 'Замечания', 'Требует внимания', $issues),
        @('diagrams', 'Схемы', 'Схемы', $diagrams),
        @('domains', 'Домены', 'Домены', $domains),
        @('trusts', 'Доверия', 'Доверия с другими лесами и доменами', $trusts),
        @('dcs', 'Контроллеры', 'Контроллеры домена', $dcs),
        @('sites', 'Подсети', 'Подсети и разделы приложений', $sites),
        @('ous', 'OU', 'Структура OU', $ous),
        @('gpo', 'GPO', 'Групповые политики', $gpo),
        @('accounts', 'Учётные записи', 'Учётные записи', $accounts),
        @('services', 'Сервисы', 'Сервисы в AD', $services)
    )
    $nav =
    foreach ($s in $sections)
    {
        if ($s[3]) { '<a href="#{0}">{1}</a>' -f $s[0], $s[1] }
    }
    $body =
    foreach ($s in $sections)
    {
        if ($s[3]) { '<h2 id="{0}">{1}</h2>{2}' -f $s[0], $s[2], $s[3] }
    }

    @"
<!doctype html>
<html lang="ru"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<script>try { if ((localStorage.getItem('adatlas-theme') || localStorage.getItem('adreport-theme')) === 'dark') document.documentElement.setAttribute('data-theme', 'dark'); } catch (e) {}</script>
<title>ADAtlas · $forest</title><style>$PageCss</style></head>
<body>
<svg width="0" height="0" style="position:absolute"><defs>
<marker id="m1" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0L10,5L0,10z" style="fill:var(--mute)"/></marker>
<marker id="m2" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0L10,5L0,10z" style="fill:var(--s1)"/></marker>
<marker id="m3" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0,0L10,5L0,10z" style="fill:var(--s2)"/></marker>
</defs></svg>
<nav class="top"><b>ADAtlas · $forest</b>$($nav -join '')<label class="theme" title="Тёмная тема"><input type="checkbox" id="dark"><i></i>Тёмная тема</label></nav>
<main>
<h1>Active Directory · $forest</h1>
<div class="sub">Снимок от $date · схемы открываются по клику</div>
<div class="chips">$chips</div>
$($body -join "`n")
<footer>Исходные данные: <a href="data.json">data.json</a> в папке отчёта</footer>
</main><div id="lb" hidden><div class="lbw"><button class="close" title="Закрыть (Esc)" aria-label="Закрыть">✕</button><div class="stage"></div><div class="col"><div class="side"><button class="lgh" title="Свернуть или развернуть обозначения">Обозначения<span></span></button><div class="lgb"></div></div><ul class="hint"><li><b>Колесо</b> — масштаб</li><li><b>Перетащить</b> — сдвиг</li><li><b>Щелчок</b> — исходный вид</li></ul></div></div></div><script>$PageJs</script></body></html>
"@
}

#endregion Отчет

#region Оформление страницы

$PageCss =
@'
:root { color-scheme: light;
  --page: #f8f9ff; --card: #fff; --sc-low: #f2f3fa; --sc: #eceef4; --sc-high: #e6e8ee;
  --ink: #191c20; --ink2: #43474e; --line: #dfe2eb; --outline: #73777f;
  --s1: #257de0; --pc: #d6e3ff; --on-pc: #001b3e; --sec: #dae2f9; --on-sec: #131c2b;
  --s2: #f47230; --mute: #b9bcc4; --bad: #dc3c3d; --warn: #fbb315;
  --err-c: #ffdad6; --on-err-c: #93000a; --warn-c: #ffdea6; --on-warn-c: #5a4300;
  --e1: 0 1px 2px rgba(0,0,0,.3), 0 1px 3px 1px rgba(0,0,0,.15); --e2: 0 1px 2px rgba(0,0,0,.3), 0 2px 6px 2px rgba(0,0,0,.15); }
:root[data-theme="dark"] { color-scheme: dark;
  --page: #111318; --card: #191c20; --sc-low: #1d2024; --sc: #212429; --sc-high: #282a2f;
  --ink: #e2e2e9; --ink2: #c3c6cf; --line: #33363c; --outline: #8d9199;
  --s1: #4d9bf2; --pc: #0f4a8f; --on-pc: #d6e3ff; --sec: #3e4759; --on-sec: #dae2f9;
  --s2: #e76624; --mute: #5c5f66; --err-c: #93000a; --on-err-c: #ffdad6; --warn-c: #5a4300; --on-warn-c: #ffdea6; }
* { box-sizing: border-box; }
body { margin: 0; background: var(--page); color: var(--ink); font: 14px/1.45 "Segoe UI", system-ui, sans-serif; }
main { max-width: 1600px; margin: 0 auto; padding: 24px 16px 48px; }
h1 { font-size: 26px; margin: 0; } h2 { font-size: 16px; margin: 32px 0 12px; color: var(--ink2); font-weight: 600; }
.sub { color: var(--ink2); margin-top: 4px; }
.chips { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 10px; }
.chip { border: 1px solid var(--line); border-radius: 999px; padding: 2px 10px; font-size: 12px; color: var(--ink2); background: var(--card); }
.chip.hot { border-color: var(--warn); color: var(--ink); }
.grid { display: grid; gap: 12px; grid-template-columns: repeat(auto-fill, minmax(150px, 1fr)); }
.card { background: var(--card); border: 1px solid var(--line); border-radius: 12px; padding: 16px; min-width: 0; }
.kpi b { display: block; font-size: 28px; font-variant-numeric: tabular-nums; } .kpi span { color: var(--ink2); font-size: 12px; }
.kpi.warn { border-color: var(--bad); } .kpi.warn b { color: var(--bad); }
.two { display: grid; gap: 12px; grid-template-columns: repeat(auto-fit, minmax(340px, 1fr)); }
.stack { display: flex; gap: 2px; height: 14px; margin: 12px 0 10px; }
.stack i { border-radius: 4px; min-width: 4px; }
.legend { display: flex; flex-wrap: wrap; gap: 4px 16px; font-size: 12px; color: var(--ink2); }
.legend em { display: inline-block; width: 10px; height: 10px; border-radius: 3px; margin-right: 6px; vertical-align: -1px; }
.legend b { color: var(--ink); font-variant-numeric: tabular-nums; }
.bars { display: grid; grid-template-columns: minmax(0, 1.3fr) 1fr 56px; gap: 6px 10px; align-items: center; font-size: 13px; }
.bars .t { height: 10px; background: var(--line); border-radius: 4px; } .bars .t i { display: block; height: 100%; border-radius: 4px; background: var(--s1); }
.bars .old i { background: var(--bad); } .bars .n { text-align: right; font-variant-numeric: tabular-nums; }
.bars > span { min-width: 0; overflow-wrap: break-word; } .bars small { display: block; color: var(--ink2); font-size: 11px; }
.flag { color: var(--bad); font-size: 11px; margin-left: 6px; white-space: nowrap; } .bars .flag { display: block; margin: 0; }
.hot { color: var(--bad); font-weight: 600; white-space: nowrap; }
.note { font-size: 12px; color: var(--ink2); margin-top: 10px; }
nav.top { position: sticky; top: 0; z-index: 5; display: flex; flex-wrap: wrap; gap: 6px; align-items: center; padding: 8px max(16px, calc((100% - 1568px) / 2)); background: var(--page); border-bottom: 1px solid var(--line); }
nav.top b { flex: none; margin-right: 8px; font-size: 13px; }
nav.top a { flex: none; padding: 3px 12px; border: 1px solid var(--line); border-radius: 999px; background: var(--card); color: var(--ink); text-decoration: none; font-size: 13px; }
nav.top a:hover, nav.top a.on { border-color: var(--s1); color: var(--s1); }
h2 { scroll-margin-top: 90px; }
a.kpi { color: inherit; text-decoration: none; } a.kpi:hover { border-color: var(--s1); }
td small a { color: var(--s1); }
.iss { display: grid; grid-template-columns: repeat(auto-fit, minmax(420px, 1fr)); gap: 0 32px; align-items: start; margin-top: 10px; }
.iss details { border-bottom: 1px solid var(--line); }
.iss summary { display: grid; grid-template-columns: 12px minmax(0, 1fr) auto; gap: 2px 10px; padding: 8px 0; align-items: baseline; cursor: pointer; list-style: none; }
.iss summary::-webkit-details-marker { display: none; }
.iss summary b::after { content: ' ▸'; color: var(--ink2); font-weight: 400; } .iss details[open] summary b::after { content: ' ▾'; }
.iss details[open] small { display: none; }
.iss .chips { margin: 0 0 10px 22px; }
.iss em, .lvls em { width: 10px; height: 10px; border-radius: 50%; display: inline-block; background: var(--mute); }
.iss .bad em, .lvls .bad em { background: var(--bad); } .iss .warn em, .lvls .warn em { background: var(--warn); }
.lvls { display: flex; flex-wrap: wrap; gap: 6px; }
.lvls button { display: inline-flex; align-items: center; gap: 6px; padding: 3px 12px; border: 1px solid var(--line); border-radius: 999px; background: var(--card); color: var(--ink); font: inherit; font-size: 13px; cursor: pointer; }
.lvls button:hover, .lvls button.on { border-color: var(--s1); color: var(--s1); }
.iss b { font-variant-numeric: tabular-nums; } .iss small { grid-column: 2 / 4; color: var(--ink2); font-size: 12px; overflow-wrap: anywhere; }
.iss .ok { display: block; color: var(--ink2); border: 0; padding: 8px 0; }
.dias { display: grid; gap: 12px; grid-template-columns: repeat(auto-fit, minmax(max(480px, calc(50% - 6px)), 1fr)); }
.dia { margin: 0; } .dia > div { height: 440px; cursor: zoom-in; display: flex; flex-direction: column; } .dia > div > svg.d { flex: 1; min-height: 0; }
.lgd { list-style: none; margin: 0; padding: 0; display: flex; flex-wrap: wrap; gap: 4px 16px; font-size: 12px; color: var(--ink2); }
.lgd li { display: flex; align-items: center; gap: 6px; white-space: nowrap; } .lgd svg.d { width: 40px; height: 18px; flex: none; }
.dia .lgd { padding-top: 8px; border-top: 1px solid var(--line); } .dia figcaption { margin-top: 10px; font-weight: 600; }
.dia figcaption span { display: block; font-weight: 400; font-size: 12px; color: var(--ink2); }
svg.d { width: 100%; height: 100%; display: block; }
.d .node rect { fill: var(--card); stroke: var(--mute); stroke-width: 1.5; }
.d .root rect { stroke: var(--s1); stroke-width: 2.5; } .d .ext rect { stroke: var(--s2); stroke-dasharray: 6 4; }
.d .bad rect { stroke: var(--bad); stroke-width: 2.5; } .d .bad text.s { fill: var(--bad); } .d .empty rect { stroke-dasharray: 5 4; }
.d .lgbox { fill: var(--page); stroke: var(--line); } .d text.lg { text-anchor: start; fill: var(--ink2); font-size: 12px; }
.d text.lbl { text-anchor: start; fill: var(--ink2); font-size: 13px; font-weight: 600; } .d .e.alt { stroke-dasharray: 8 5; }
.d .warn rect { stroke: var(--warn); stroke-width: 2.5; }
.d text { text-anchor: middle; fill: var(--ink); font: 12px "Segoe UI", sans-serif; } .d text.h { font-weight: 600; font-size: 14px; }
.d text.s { fill: var(--ink2); }
.d .site rect { fill: var(--page); stroke: var(--line); stroke-width: 1.5; } .d .site text { text-anchor: start; fill: var(--ink2); font-weight: 600; }
.d .e { fill: none; stroke: var(--mute); stroke-width: 2; } .d .e.x { stroke: var(--s1); }
.d .e.t { stroke: var(--s2); stroke-dasharray: 6 4; } .d .e.tree { stroke-dasharray: 2 4; }
.d .pill rect { fill: var(--page); stroke: var(--line); } .d .pill text { font-size: 11px; fill: var(--ink2); }
table { width: 100%; border-collapse: collapse; font-size: 13px; } th { text-align: left; color: var(--ink2); font-weight: 600; font-size: 12px; background: var(--card); }
th, td { padding: 7px 8px; border-bottom: 1px solid var(--line); } tr:last-child td { border-bottom: 0; }
td.n, th.n { text-align: right; font-variant-numeric: tabular-nums; } td.n { white-space: nowrap; } td small { display: block; color: var(--ink2); font-size: 11px; }

.tag { display: inline-block; font-size: 11px; border-radius: 4px; padding: 0 6px; margin-right: 4px; background: var(--line); }
.tag.role { background: var(--s1); color: #fff; } .tag.bad { background: var(--bad); color: #fff; } .tag.warn { background: var(--warn); color: #0b0b0b; }
.scroll { overflow-x: auto; } td b { white-space: nowrap; }
.svc { display: grid; gap: 12px; grid-template-columns: repeat(auto-fill, minmax(300px, 1fr)); } .svc .wide { grid-column: 1 / -1; }
td .fold .chips { margin-left: 0; }
.head { display: flex; justify-content: space-between; align-items: baseline; gap: 12px; }
button.lnk { border: 0; background: none; color: var(--s1); cursor: pointer; font: inherit; font-size: 12px; padding: 0; }
.ou { margin-top: 10px; }
.ou summary, .ou .row, .ou .hd { display: grid; grid-template-columns: minmax(0, 1fr) 96px 96px 48px; gap: 8px; padding: 4px 6px; border-radius: 6px; font-size: 13px; align-items: center; }
.ou summary { cursor: pointer; list-style: none; } .ou summary::-webkit-details-marker { display: none; }
.ou summary:hover, .ou .row:hover { background: var(--page); }
.ou .nm { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; } .ou .nm .tag { margin: 0 0 0 6px; }
.ou summary .nm::before { content: '▸'; display: inline-block; width: 14px; color: var(--ink2); }
.ou details[open] > summary .nm::before { content: '▾'; } .ou .row .nm { padding-left: 14px; }
.ou summary > span + span, .ou .row > span + span, .ou .hd span + span { text-align: right; font-variant-numeric: tabular-nums; color: var(--ink2); }
.ou .hd { color: var(--ink2); font-size: 12px; border-bottom: 1px solid var(--line); border-radius: 0; margin-bottom: 4px; }
.ou .kids { margin-left: 12px; border-left: 1px solid var(--line); padding-left: 6px; }
.box { max-height: 340px; overflow: auto; margin-top: 10px; }
.fold summary { cursor: pointer; padding: 4px 0; font-size: 13px; } .fold summary span { color: var(--ink2); }
.fold .chips, .iss .chips, .ou .chips { max-height: 260px; overflow: auto; align-content: flex-start; }
.fold .chips { margin: 2px 0 8px 16px; }
.nets { display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr)); gap: 0 24px; align-items: start; margin-top: 8px; }
.nets .fold { border-bottom: 1px solid var(--line); } .nets .fold .chips { margin-left: 0; } .ou .chips { margin: 4px 0 8px 20px; }
.chip.more { border-style: dashed; }
.folds { margin-top: 12px; border-top: 1px solid var(--line); padding-top: 6px; }
.bars .fold summary { font-size: 11px; color: var(--ink2); padding: 0; }
td .fold summary { padding: 0; }
.gpo summary, .gpo .row, .gpo .hd { grid-template-columns: minmax(0, 1fr) 150px 90px 64px; }
.os summary, .os .row { grid-template-columns: minmax(0, 1fr) minmax(60px, 30%) 44px; }
.os .t { height: 10px; background: var(--line); border-radius: 4px; } .os .t i { display: block; height: 100%; border-radius: 4px; background: var(--s1); }
.os .old i { background: var(--bad); }
.priv summary, .priv .row, .priv .hd { grid-template-columns: minmax(150px, 1fr) var(--cols); min-width: max-content; }
.ou.priv { overflow-x: auto; } .priv .hd span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
footer { margin-top: 32px; color: var(--ink2); font-size: 12px; } footer a { color: var(--s1); }
#lb { position: fixed; inset: 0; background: rgba(0,0,0,.8); z-index: 9; padding: max(2vh, 28px) max(2vw, 28px); box-sizing: border-box; }
#lb .lbw { position: relative; height: 100%; background: var(--card); border-radius: 12px; }
#lb .stage { position: absolute; inset: 0; padding: 16px; box-sizing: border-box; border-radius: 12px; overflow: hidden; cursor: grab; }
#lb .stage:active { cursor: grabbing; } #lb .stage svg.d { width: 100%; height: 100%; }
#lb .col { position: absolute; z-index: 2; top: 14px; right: 14px; max-height: calc(100% - 28px); display: flex; flex-direction: column; align-items: stretch; gap: 10px; }
#lb .side, #lb .hint { background: var(--card); border: 1.5px solid var(--s1); box-shadow: 0 4px 18px rgba(0,0,0,.22); border-radius: 10px; padding: 12px 16px; }
#lb .side { min-height: 0; overflow: auto; } #lb .side[hidden] { display: none; }
#lb .side .lgd { flex-direction: column; gap: 8px; font-size: 13px; color: var(--ink); }
#lb .lgh { display: flex; align-items: center; justify-content: space-between; gap: 12px; width: 100%; margin: 0 0 8px; padding: 0; border: 0; background: none; color: var(--ink); font: inherit; font-weight: 600; font-size: 13px; cursor: pointer; }
#lb .lgh span { width: 28px; height: 28px; margin: -4px -6px -4px 0; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; color: var(--s1); }
#lb .lgh span::before { content: '▴'; font-size: 22px; line-height: 1; } #lb .lgh:hover span { background: color-mix(in srgb, var(--s1) 12%, transparent); }
#lb .side.min .lgh { margin: 0; } #lb .side.min .lgh span::before { content: '▾'; } #lb .side.min .lgb { display: none; }
#lb .col.min .hint { display: none; }
#lb .hint { flex: none; margin: 0; list-style: none; display: flex; flex-direction: column; gap: 8px; font-size: 13px; color: var(--ink2); white-space: nowrap; }
#lb .hint b { color: var(--ink); font-weight: 600; }
#lb .close { position: absolute; z-index: 3; top: -20px; right: -20px; width: 40px; height: 40px; border-radius: 50%; border: 0; background: var(--bad); color: #fff; font-size: 20px; line-height: 40px; padding: 0; cursor: pointer; box-shadow: 0 3px 12px rgba(0,0,0,.3); }
#lb .close:hover { filter: brightness(1.15); transform: scale(1.08); }
#lb[hidden] { display: none; }
nav.top .theme { margin-left: auto; display: inline-flex; align-items: center; gap: 8px; font-size: 13px; font-weight: 500; color: var(--ink2); cursor: pointer; user-select: none; }
nav.top .theme input { display: none; }
nav.top .theme i { position: relative; width: 44px; height: 24px; border-radius: 12px; border: 2px solid var(--outline); background: var(--sc-high); box-sizing: border-box; transition: background .2s, border-color .2s; }
nav.top .theme i::after { content: ''; position: absolute; top: 4px; left: 4px; width: 12px; height: 12px; border-radius: 50%; background: var(--outline); transition: all .2s; }
nav.top .theme input:checked + i { background: var(--s1); border-color: var(--s1); }
nav.top .theme input:checked + i::after { top: 2px; left: 22px; width: 16px; height: 16px; background: #fff; }
/* Material Design 3: поверхности, кнопки, чипы и таблицы поверх базовой раскладки */
body { font: 14px/1.5 "Segoe UI Variable Text", "Segoe UI", Roboto, system-ui, sans-serif; letter-spacing: .1px; }
h1 { font-size: 28px; font-weight: 400; } h2 { font-size: 22px; font-weight: 400; color: var(--ink); margin: 40px 0 16px; }
.card { border: 0; border-radius: 16px; padding: 20px; box-shadow: var(--e1); }
.kpi { transition: box-shadow .15s; } .kpi b { font-size: 32px; font-weight: 400; line-height: 1.2; } .kpi span { font-weight: 500; letter-spacing: .4px; }
a.kpi:hover { box-shadow: var(--e2); } .kpi.warn { background: var(--err-c); } .kpi.warn b, .kpi.warn span { color: var(--on-err-c); }
nav.top { gap: 4px; padding-top: 10px; padding-bottom: 10px; background: var(--sc); border-bottom: 0; box-shadow: var(--e1); }
nav.top b { font-size: 16px; font-weight: 500; margin-right: 16px; }
nav.top a { border: 0; border-radius: 16px; padding: 5px 14px; background: none; color: var(--ink2); font-weight: 500; letter-spacing: .1px; }
nav.top a:hover { background: color-mix(in srgb, var(--ink) 8%, transparent); color: var(--ink); }
nav.top a.on { background: var(--sec); color: var(--on-sec); border-color: transparent; }
.lvls { gap: 0; } .lvls button { border-radius: 0; border-color: var(--outline); padding: 5px 14px; margin-left: -1px; background: none; font-weight: 500; }
.lvls button:first-child { border-radius: 20px 0 0 20px; margin-left: 0; } .lvls button:last-child { border-radius: 0 20px 20px 0; }
.lvls button:hover { background: color-mix(in srgb, var(--ink) 8%, transparent); color: var(--ink); border-color: var(--outline); }
.lvls button.on { background: var(--sec); color: var(--on-sec); border-color: var(--outline); }
.lvls button.on::before { content: '✓'; margin-right: -2px; }
button.lnk { font-weight: 500; font-size: 13px; padding: 4px 10px; border-radius: 16px; letter-spacing: .1px; }
button.lnk:hover { background: color-mix(in srgb, var(--s1) 10%, transparent); }
.chip { border-radius: 8px; border-color: var(--line); padding: 3px 10px; background: none; font-weight: 500; }
.chip.hot { background: var(--warn-c); color: var(--on-warn-c); border-color: transparent; } .chip.off { opacity: .5; }
.tag { border-radius: 6px; padding: 1px 8px; font-weight: 500; background: var(--sec); color: var(--on-sec); }
.tag.role { background: var(--pc); color: var(--on-pc); } .tag.bad { background: var(--err-c); color: var(--on-err-c); }
.tag.warn { background: var(--warn-c); color: var(--on-warn-c); }
.stack { height: 12px; gap: 3px; } .stack i { border-radius: 6px; }
.bars .t, .os .t { height: 8px; background: var(--sc-high); border-radius: 4px; }
th { font-weight: 500; font-size: 12px; letter-spacing: .4px; color: var(--ink2); } th, td { padding: 10px 12px; border-color: var(--line); }
tbody tr:hover td { background: var(--sc-low); }
.ou summary, .ou .row { border-radius: 8px; padding: 6px 8px; } .ou summary:hover, .ou .row:hover { background: color-mix(in srgb, var(--ink) 6%, transparent); }
.iss summary { padding: 10px 8px; border-radius: 8px; } .iss summary:hover { background: color-mix(in srgb, var(--ink) 6%, transparent); }
.fold summary { border-radius: 8px; padding: 5px 8px; margin-left: -8px; } .fold summary:hover { background: color-mix(in srgb, var(--ink) 6%, transparent); }
.d .site rect { fill: var(--sc-low); } .d .pill rect { fill: var(--sc-low); }
#lb { background: rgba(0,0,0,.6); } #lb .lbw { border-radius: 28px; box-shadow: var(--e2); } #lb .stage { border-radius: 28px; padding: 24px; }
#lb .side, #lb .hint { background: var(--sc-low); border-radius: 16px; } #lb .col { top: 18px; right: 18px; max-height: calc(100% - 36px); }
.grid.kpis { grid-template-columns: repeat(var(--n), minmax(0, 1fr)); }
@media (max-width: 1500px) { .grid.kpis { grid-template-columns: repeat(var(--h), minmax(0, 1fr)); } }
@media (max-width: 900px) { .grid.kpis { grid-template-columns: repeat(auto-fill, minmax(140px, 1fr)); } }
/* Прокручиваемая таблица без верхнего отступа: иначе в нём видны строки над прилипшим заголовком */
.card.tall { max-height: 520px; overflow: auto; padding-top: 0; } .card.tall th { position: sticky; top: 0; z-index: 1; padding-top: 18px; }
@media (max-width: 600px) { .dias, .two, .svc { grid-template-columns: 1fr; } .dia > div { height: 260px; } }
'@

$PageJs =
@'
var dark = document.getElementById('dark');
function theme(on) { document.documentElement.setAttribute('data-theme', on ? 'dark' : 'light'); dark.checked = on; }
try { theme((localStorage.getItem('adatlas-theme') || localStorage.getItem('adreport-theme')) === 'dark'); } catch (e) { theme(false); }
dark.onchange = function () { theme(dark.checked); try { localStorage.setItem('adatlas-theme', dark.checked ? 'dark' : 'light'); } catch (e) {} };
var lb = document.getElementById('lb'), box = lb.querySelector('.stage'), col = lb.querySelector('.col'), side = lb.querySelector('.side'), vb0 = null, vb = null, drag = null;
function apply() { box.firstElementChild.setAttribute('viewBox', vb.join(' ')); }
document.querySelectorAll('.dia > div').forEach(function (d) {
  d.onclick = function () {
    var lg = d.querySelector('.lgd');
    box.innerHTML = '';
    side.querySelector('.lgb').innerHTML = '';
    box.appendChild(d.firstElementChild.cloneNode(true));
    if (lg) side.querySelector('.lgb').appendChild(lg.cloneNode(true));
    side.hidden = !lg;
    fold(side.classList.contains('min'));
    vb0 = box.firstElementChild.getAttribute('viewBox').split(' ').map(Number);
    vb = vb0.slice();
    lb.hidden = false;
  };
});
box.addEventListener('wheel', function (e) {
  e.preventDefault();
  var r = box.getBoundingClientRect(), k = e.deltaY > 0 ? 1.2 : 1 / 1.2;
  var s = Math.max(vb[2] / r.width, vb[3] / r.height);
  var px = vb[0] + (e.clientX - r.left - (r.width - vb[2] / s) / 2) * s, py = vb[1] + (e.clientY - r.top - (r.height - vb[3] / s) / 2) * s;
  var w = Math.min(Math.max(vb[2] * k, vb0[2] / 20), vb0[2] * 2), f = w / vb[2];
  vb = [px - (px - vb[0]) * f, py - (py - vb[1]) * f, w, vb[3] * f];
  apply();
}, { passive: false });
box.onmousedown = function (e) { drag = { x: e.clientX, y: e.clientY, vb: vb.slice(), moved: false }; e.preventDefault(); };
window.addEventListener('mousemove', function (e) {
  if (!drag) return;
  var r = box.getBoundingClientRect(), s = Math.max(vb[2] / r.width, vb[3] / r.height);
  var dx = e.clientX - drag.x, dy = e.clientY - drag.y;
  if (Math.abs(dx) + Math.abs(dy) > 3) drag.moved = true;
  vb = [drag.vb[0] - dx * s, drag.vb[1] - dy * s, vb[2], vb[3]];
  apply();
});
window.addEventListener('mouseup', function () { setTimeout(function () { drag = null; }, 0); });
box.onclick = function (e) { e.stopPropagation(); if (drag && drag.moved) return; vb = vb0.slice(); apply(); };
col.onclick = function (e) { e.stopPropagation(); };
function fold(min) { side.classList.toggle('min', min); col.classList.toggle('min', min && !side.hidden); }
try { fold(localStorage.getItem('adatlas-legend') === 'min'); } catch (e) {}
side.querySelector('.lgh').onclick = function () {
  var min = !side.classList.contains('min');
  fold(min);
  try { localStorage.setItem('adatlas-legend', min ? 'min' : 'full'); } catch (e) {}
};
lb.onclick = function () { lb.hidden = true; };
lb.querySelector('.close').onclick = function (e) { e.stopPropagation(); lb.hidden = true; };
document.onkeydown = function (e) { if (e.key === 'Escape') lb.hidden = true; };
var navs = {};
document.querySelectorAll('nav.top a').forEach(function (a) { navs[a.getAttribute('href').slice(1)] = a; });
var heads = document.querySelectorAll('h2[id]');
function mark() {
  var cur = heads.length ? heads[0].id : '';
  heads.forEach(function (h) { if (h.getBoundingClientRect().top < 100) cur = h.id; });
  for (var k in navs) navs[k].classList.toggle('on', k === cur);
}
window.addEventListener('scroll', mark, { passive: true });
mark();
document.querySelectorAll('.lvls button').forEach(function (b) {
  b.addEventListener('click', function () {
    var lvl = b.getAttribute('data-lvl');
    b.parentNode.querySelectorAll('button').forEach(function (x) { x.classList.toggle('on', x === b); });
    document.querySelectorAll('.iss details').forEach(function (d) { d.hidden = !!lvl && !d.classList.contains(lvl); });
  });
});
document.querySelectorAll('button[data-all]').forEach(function (b) {
  b.onclick = function () {
    var on = b.getAttribute('data-all') === '1';
    document.querySelectorAll(b.getAttribute('data-for') + ' details').forEach(function (d) { d.open = on; });
  };
});
'@

#endregion Оформление страницы

#region Выбор домена

# Функция собирает варианты сканирования: все домены леса, каждый домен и домены доверенных лесов
function Get-ScanChoice
{
    param([hashtable]$Params, [hashtable]$Cred)
    $forest = Get-ADForest @Params
    $domains = @($forest.Domains | Sort-Object -Property @{ e={$_ -ne $forest.RootDomain} }, @{ e={$_} })
    $choices = [System.Collections.Generic.List[object]]::new()
    $add =
    {
        param([string]$Group, [string]$Title, [string]$Server, [string[]]$Domains, [string]$Note, [string]$Forest)
        $item =
        [pscustomobject] `
        @{
            Group   = $Group
            Title   = $Title
            Server  = $Server
            Domains = $Domains
            Note    = $Note
            Forest  = $Forest
        }
        $choices.Add($item)
    }

    # Пункт «Все домены леса» — только если доменов больше одного, иначе он повторяет единственный домен
    $local = "Лес $($forest.Name)"
    if ($domains.Count -gt 1) { & $add $local ('Все домены леса ({0})' -f $domains.Count) $Params.Server @() '' $forest.Name }
    foreach ($name in $domains)
    {
        $note = if ($name -eq $forest.RootDomain) { 'корень леса' } else { '' }
        & $add $local $name $Params.Server @($name) $note
    }

    # Доверия смотрим во всех доменах леса: внешнее доверие может быть у любого из них. В $seen — уже
    # показанные домены: один домен бывает целью внешнего доверия и одновременно доменом доверенного леса
    $seen = @{}
    foreach ($name in $domains)
    {
        $trusts = @()
        try { $trusts = @(Get-ADTrust -Server $name @Cred -Filter * | Where-Object { -not $_.IntraForest }) }
        catch { Write-Warning -Message "Домен ${name}: доверия не прочитаны" }
        foreach ($t in $trusts)
        {
            $target = [string]$t.Target
            if ($seen.ContainsKey($target)) { continue }
            $seen[$target] = $true

            # Исходящее доверие: тот лес нам не доверяет, читать его можно только с его учётной записью
            $note = if ("$($t.Direction)" -eq 'Outbound') { 'одностороннее, нужен -Credential из того леса' } else { '' }
            if (-not $t.ForestTransitive)
            {
                & $add 'Внешние доверия' $target $target @($target) $note
                continue
            }
            try
            {
                $other = Get-ADForest -Server $target @Cred
                $otherGroup = "Доверенный лес $($other.Name)"
                $otherDomains = @($other.Domains | Sort-Object -Property @{ e={$_ -ne $other.RootDomain} }, @{ e={$_} })
                if ($otherDomains.Count -gt 1)
                {
                    & $add $otherGroup ('Все домены леса ({0})' -f $otherDomains.Count) $target @() $note $other.Name
                }
                foreach ($otherName in $otherDomains)
                {
                    if ($otherName -ne $target -and $seen.ContainsKey($otherName)) { continue }
                    $seen[$otherName] = $true
                    $marks = @(if ($otherName -eq $other.RootDomain) { 'корень леса' }) + @(if ($note) { $note })
                    & $add $otherGroup $otherName $otherName @($otherName) ($marks -join ' · ')
                }
            }
            catch
            {
                & $add "Доверенный лес $target" $target $target @($target) 'список доменов не прочитан'
            }
        }
    }
    $choices
}

# Функция проверяет, можно ли выбирать стрелками: нужна обычная консоль с VT, без перенаправленного ввода
function Test-MenuKeys
{
    $Host.Name -eq 'ConsoleHost' -and $Host.UI.SupportsVirtualTerminal -and -not [Console]::IsInputRedirected
}

# Функция ждёт нажатия клавиши и возвращает её имя: UpArrow, Enter, Escape
function Read-MenuKey
{
    [string][Console]::ReadKey($true).Key
}

# Функция возвращает номер пункта после нажатия клавиши: стрелки ходят по кругу, Home и End — к краям
function Get-MenuMove
{
    param([int]$Index, [string]$Key, [int]$Count)
    switch ($Key)
    {
        'UpArrow'   { ($Index - 1 + $Count) % $Count }
        'DownArrow' { ($Index + 1) % $Count }
        'PageUp'    { [math]::Max(0, $Index - 10) }
        'PageDown'  { [math]::Min($Count - 1, $Index + 10) }
        'Home'      { 0 }
        'End'       { $Count - 1 }
        default     { $Index }
    }
}

# Функция собирает строку меню из кусков (текст, цвет SGR) в последовательностях VT: строка стирается целиком,
# отступ ставится позицией курсора. Пробелы в начале строки не годятся: Windows Terminal теряет их при перерисовке
function Format-MenuLine
{
    param([int]$Indent, [object[]]$Parts, [int]$Width)
    $e = [char]27
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.Append(('{0}[2K{0}[{1}G' -f $e, ($Indent + 1)))
    $used = $Indent
    foreach ($p in $Parts)
    {
        if ($used -ge $Width - 1) { break }
        $text = Get-Short $p[0] ($Width - 1 - $used)
        [void]$sb.Append(('{0}[{1}m{2}{0}[0m' -f $e, $p[1], $text))
        $used += $text.Length
    }
    $sb.ToString()
}

# Функция показывает меню выбора стрелками и возвращает выбранный пункт или $null, если нажат Esc
function Show-ScanMenu
{
    param([object[]]$Choices)
    $e = [char]27
    $width = 100
    $height = 30
    try
    {
        $width = [Console]::WindowWidth
        $height = [Console]::WindowHeight
    }
    catch { }

    # Строки меню: заголовок группы (номер -1) и её пункты
    $rows = [System.Collections.Generic.List[object]]::new()
    $group = $null
    for ($i = 0; $i -lt $Choices.Count; $i++)
    {
        if ($Choices[$i].Group -ne $group)
        {
            $group = $Choices[$i].Group
            $rows.Add(@(-1, $group))
        }
        $rows.Add(@($i, ''))
    }
    $view = [math]::Max(4, [math]::Min($rows.Count, $height - 10))

    # Колонки: полоса выбора одной ширины у всех пунктов, пояснения начинаются с одного места
    $titleW = ($Choices | ForEach-Object { "$($_.Title)".Length } | Measure-Object -Maximum).Maximum
    $titleW = [math]::Min($titleW, [math]::Max(10, $width - 30))

    # Цвета SGR: 96 — голубой, 97 — белый, 37 — серый, 90 — тёмно-серый, 30;106 — чёрный на голубом
    $title = 'ADAtlas · что сканировать?'
    $line = '─' * ($title.Length + 4)
    $head =
        (Format-MenuLine 2 @(, @("┌$line┐", '36')) $width),
        (Format-MenuLine 2 @(@('│  ', '36'), @($title, '97'), @('  │', '36')) $width),
        (Format-MenuLine 2 @(, @("└$line┘", '36')) $width)
    Write-Host -Object ''
    Write-Host -Object ($head -join "`n")

    $sel = 0
    $first = 0
    $drawn = 0
    Write-Host -Object "$e[?25l" -NoNewline
    try
    {
        while ($true)
        {
            # Окно прокрутки держит выбранный пункт на виду, а над первым пунктом группы — её заголовок
            $at = 0
            while ($rows[$at][0] -ne $sel)
            {
                $at++
            }
            if ($at -lt $first) { $first = $at }
            if ($at -ge $first + $view) { $first = $at - $view + 1 }
            if ($at -eq $first -and $first -gt 0 -and $rows[$first - 1][0] -eq -1) { $first-- }

            $lines = [System.Collections.Generic.List[string]]::new()
            $above = if ($first -gt 0) { "↑ ещё $first" } else { '' }
            $lines.Add((Format-MenuLine 4 @(, @($above, '90')) $width))
            for ($r = $first; $r -lt $first + $view; $r++)
            {
                $num, $text = $rows[$r]
                if ($num -lt 0)
                {
                    $lines.Add((Format-MenuLine 2 @(, @($text, '96')) $width))
                    continue
                }
                $c = $Choices[$num]
                $name = (Get-Short $c.Title $titleW).PadRight($titleW)
                $note = if ($c.Note) { "  $($c.Note)" } else { '' }
                if ($num -eq $sel) { $parts = @("  ► $name ", '30;106'), @($note, '37') }
                else { $parts = @("    $name ", '37'), @($note, '90') }
                $lines.Add((Format-MenuLine 2 $parts $width))
            }
            $rest = $rows.Count - $first - $view
            $below = if ($rest -gt 0) { "↓ ещё $rest" } else { '' }
            $lines.Add((Format-MenuLine 4 @(, @($below, '90')) $width))
            $help =
                @('↑↓', '97'), @(' выбор   ', '90'), @('Enter', '97'),
                @(' сканировать   ', '90'), @('Esc', '97'), @(' выход', '90')
            $lines.Add((Format-MenuLine 2 $help $width))

            # Перерисовка поверх прежнего меню: курсор поднимается на столько строк, сколько их было
            $up = if ($drawn) { '{0}[{1}F' -f $e, $drawn } else { '' }
            Write-Host -Object ('{0}{1}' -f $up, ($lines -join "`n"))
            $drawn = $lines.Count

            $key = Read-MenuKey
            if ($key -eq 'Enter') { return $Choices[$sel] }
            if ($key -eq 'Escape') { return }
            $sel = Get-MenuMove $sel $key $Choices.Count
        }
    }
    finally
    {
        Write-Host -Object "$e[?25h" -NoNewline
    }
}

# Функция превращает выбранный пункт меню в область сканирования; пункт «Все домены леса» — весь его лес
function Get-PickScope
{
    param($Pick)
    if ($Pick.Domains.Count) { return $Pick }
    [pscustomobject]@{ Title="все домены леса $($Pick.Forest)"; Server=$Pick.Server; Domains=@() }
}

# Функция определяет, что сканировать: по -Domain, а без него спрашивает пользователя
function Select-ScanScope
{
    param([hashtable]$Params, [hashtable]$Cred, [string]$Domain)
    $forestName = (Get-ADForest @Params).Name
    $all = Get-PickScope ([pscustomobject]@{ Server=$Params.Server; Domains=@(); Forest=$forestName })
    if ($Domain -eq '*') { return $all }

    $choices = @(Get-ScanChoice -Params $Params -Cred $Cred)
    if ($Domain)
    {
        $found = @($choices | Where-Object { $_.Domains.Count -and $_.Title -eq $Domain })
        if ($found.Count) { return $found[0] }

        # Домена нет в списке: читаем его лес напрямую по имени
        return [pscustomobject]@{ Title=$Domain; Server=$Domain; Domains=@($Domain) }
    }

    # Выбирать не из чего или запуск без консоли — берём весь лес
    if ($choices.Count -le 1 -or -not [Environment]::UserInteractive) { return $all }

    # Стрелками — в обычной консоли; в ISE и при перенаправленном вводе — по номеру
    if (Test-MenuKeys)
    {
        $pick = Show-ScanMenu $choices
        if ($null -eq $pick) { return }
        return Get-PickScope $pick
    }

    $group = ''
    for ($i = 0; $i -lt $choices.Count; $i++)
    {
        $c = $choices[$i]
        if ($c.Group -ne $group)
        {
            $group = $c.Group
            Write-Host -Object $group -ForegroundColor Cyan
        }
        $note = if ($c.Note) { " · $($c.Note)" } else { '' }
        Write-Host -Object ('  [{0}] {1}{2}' -f $i, $c.Title, $note)
    }
    while ($true)
    {
        $answer = Read-Host -Prompt 'Номер (Enter — все домены леса)'
        if (-not $answer) { return $all }
        $n = 0
        if ([int]::TryParse($answer, [ref]$n) -and $n -ge 0 -and $n -lt $choices.Count)
        {
            return Get-PickScope $choices[$n]
        }
        Write-Host -Object "Нужен номер от 0 до $($choices.Count - 1)" -ForegroundColor Yellow
    }
}

#endregion Выбор домена

#region Main

if (-not (Get-Module -ListAvailable -Name ActiveDirectory))
{
    $IsClient = (Get-CimInstance -ClassName Win32_OperatingSystem).ProductType -eq 1
    $InstallCmd = 'Install-WindowsFeature RSAT-AD-PowerShell'
    if ($IsClient) { $InstallCmd = 'Add-WindowsCapability -Online -Name ''Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0''' }
    Write-Host -Object 'Нет модуля ActiveDirectory (RSAT). Сам скрипт ничего не ставит; установка от администратора:' -ForegroundColor Red
    Write-Host -Object $InstallCmd -ForegroundColor Yellow

    # При запуске двойным щелчком или «Выполнить с помощью PowerShell» окно закрылось бы раньше, чем сообщение прочитают
    if ([Environment]::UserInteractive -and $Host.Name -eq 'ConsoleHost' -and -not [Console]::IsInputRedirected)
    {
        Write-Host -Object 'Нажмите любую клавишу, чтобы закрыть окно'
        [void][Console]::ReadKey($true)
    }
    exit 1
}
Import-Module -Name ActiveDirectory

$AdCred = @{}
if ($Credential) { $AdCred.Credential = $Credential }
if (-not $Target) { $Target = [string](Get-ADDomainController -Discover -Service PrimaryDC).HostName }
Write-Host -Object "Контроллер: $Target" -ForegroundColor Cyan

$Scope = Select-ScanScope -Params (@{ Server=$Target } + $AdCred) -Cred $AdCred -Domain $Domain
if (-not $Scope)
{
    Write-Host -Object 'Выход без сбора данных' -ForegroundColor Yellow
    return
}
Write-Host -Object "Собираю данные: $($Scope.Title)" -ForegroundColor Cyan
$Snap = Get-AdSnapshot -Params (@{ Server=$Scope.Server } + $AdCred) -Cred $AdCred -Only $Scope.Domains

# В имени папки — лес или выбранный домен, чтобы отчёты разных доменов не путались
$Label = $Snap.Forest
if (@($Scope.Domains).Count) { $Label = $Scope.Domains[0] }
$RunName  = '{0}_{1}' -f (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'), $Label

# Полный путь нужен методам .NET: относительный -OutDir они считали бы от другой папки
$RunDir   = (New-Item -ItemType Directory -Path (Join-Path -Path $OutDir -ChildPath $RunName) -Force).FullName
$JsonPath = Join-Path -Path $RunDir -ChildPath 'data.json'
$HtmlPath = Join-Path -Path $RunDir -ChildPath 'index.html'

# Set-Content -Encoding UTF8 в PowerShell 5.1 пишет BOM, а строгие разборщики JSON на нём спотыкаются
[System.IO.File]::WriteAllText($JsonPath, ($Snap | ConvertTo-Json -Depth 6), [System.Text.UTF8Encoding]::new($false))
New-SummaryHtml $Snap | Set-Content -Path $HtmlPath -Encoding UTF8

Write-Host -Object "Готово: $HtmlPath" -ForegroundColor Green

# На сервере без браузера или в планировщике открыть отчёт нечем: это не ошибка, отчёт уже сохранён
if ([Environment]::UserInteractive)
{
    try { Invoke-Item -Path $HtmlPath }
    catch { Write-Warning -Message "Отчёт не открылся: $($_.Exception.Message)" }
}

#endregion Main
