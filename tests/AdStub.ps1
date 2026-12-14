<#
    .SYNOPSIS
        Заглушки чтения AD по LDAP для тестов
    .DESCRIPTION
        Перекрывают функции скрипта, которые ходят в сеть: Find-LdapEntry, Get-LdapRootDse, Get-ReplFailure
        и Resolve-Ipv4. Загружаются после скрипта, поэтому одноимённые функции заглушек важнее.
        Отвечают из модели леса, которую строит Set-StubForest по описанию компании: Small или Big.
        Снимок затем собирает настоящий Get-AdSnapshot, поэтому новые поля отчёта в тестах дописывать не нужно.

        Small — одна компания, один домен, два офиса.
        Big   — холдинг: два дерева, восемь доменов, 25 сайтов по регионам, доверия с другими лесами
                и типичные проблемы: недоступные домен и DC, ошибки репликации, подсети без сайта, вложенные
                и циклические группы, участники других лесов, истекающий сертификат CA, устаревшие ОС.
    .NOTES
    ===========================================================================
        Название:       AdStub.ps1
        Автор:          Vibe Coder
        Организация:
        Изменен:        14.12.2026
        Версия:         3.0.0
    ===========================================================================
#>

#Requires -Version 5.1
Set-StrictMode -Version Latest

#region Конфигурация

# Модель текущего леса, её заполняет Set-StubForest
$StubModel = $null

# Имена для учёток
$StubFirst =
    'alex', 'anna', 'boris', 'chen', 'daria', 'david', 'elena', 'emma', 'felix', 'hana', 'igor', 'irina',
    'james', 'jin', 'julia', 'kenji', 'lena', 'li', 'maria', 'mark', 'max', 'mei', 'nikita', 'olga',
    'pavel', 'peter', 'rahul', 'sara', 'sergey', 'sofia', 'tomas', 'vera', 'wei', 'yuki', 'yuri', 'zoe'
$StubLast =
    'abe', 'bauer', 'chen', 'costa', 'dubois', 'fischer', 'garcia', 'ivanov', 'jensen', 'kato', 'kim', 'kowalski',
    'kuznetsov', 'lee', 'lopez', 'meyer', 'morozov', 'muller', 'nakamura', 'nguyen', 'novak', 'orlov', 'park',
    'petrov', 'rossi', 'sato', 'schmidt', 'smirnov', 'sokolov', 'suzuki', 'tan', 'tanaka', 'volkov', 'wagner',
    'wang', 'weber', 'wong', 'yamada', 'zhang'

# Описания компаний. Сайт: имя, сайт-концентратор, число подсетей. DC домена: «сайт:число», r — RODC
$StubProfiles =
@{
    Small =
    @{
        Forest     = 'alpha.local'
        Company    = 'Alpha'
        RecycleBin = $false
        Sites      = @(@('Main', '', 2), @('Branch', 'Main', 1))
        Domains    =
        @(
            @{ Name='alpha.local'; NetBios='ALPHA'; Prefix='AL'; Users=150; Comps=110; Dcs=@('Main:2', 'Branch:1') }
        )
        Pki        = 'single'
        Dhcp       = @('al-dc01.alpha.local')
    }
    Big =
    @{
        Forest      = 'holding.local'
        Company     = 'Holding'
        RecycleBin  = $true
        Sites       =
        @(
            @('SG-HQ', '', 4), @('US-Dallas', 'SG-HQ', 2), @('US-NewYork', 'US-Dallas', 1), @('US-Chicago', 'US-Dallas', 1),
            @('EU-Frankfurt', 'SG-HQ', 3), @('EU-Berlin', 'EU-Frankfurt', 2), @('EU-Paris', 'EU-Frankfurt', 2),
            @('EU-Madrid', 'EU-Frankfurt', 1), @('EU-Warsaw', 'EU-Frankfurt', 1), @('EU-Prague', 'EU-Frankfurt', 1),
            @('EU-Lisbon', 'EU-Frankfurt', 1), @('RU-Moscow', 'SG-HQ', 3), @('RU-SPB', 'RU-Moscow', 2),
            @('RU-Ekaterinburg', 'RU-Moscow', 1), @('RU-Novosibirsk', 'RU-Moscow', 1), @('RU-Kazan', 'RU-Moscow', 1),
            @('AS-Tokyo', 'SG-HQ', 3), @('AS-Seoul', 'AS-Tokyo', 1), @('AS-Bangkok', 'AS-Tokyo', 2),
            @('AS-Jakarta', 'AS-Tokyo', 1), @('AS-Manila', 'AS-Tokyo', 1), @('AS-Hanoi', 'AS-Tokyo', 1),
            @('AS-KualaLumpur', 'AS-Tokyo', 1), @('DR-Singapore', 'SG-HQ', 1), @('Default-First-Site-Name', '', 0)
        )
        ExtraLinks  = @(, @('EU-Frankfurt', 'RU-Moscow', 200, 60))
        MultiLinks  = @(, @('ASEAN-Ring', 'AS-Bangkok', 'AS-Hanoi', 'AS-KualaLumpur'))
        Orphans     = @('192.168.250.0/24', '172.31.0.0/16')
        Domains     =
        @(
            @{ Name='holding.local'; NetBios='HOLDING'; Prefix='HQ'; Users=500; Comps=260; Dcs=@('SG-HQ:3', 'US-Dallas:1', 'DR-Singapore:1') }
            @{ Name='ru.holding.local'; NetBios='RU'; Prefix='RU'; Users=2200; Comps=1500; Dcs=@('RU-Moscow:2', 'RU-SPB:1', 'RU-Ekaterinburg:1', 'RU-Novosibirsk:1', 'RU-Kazan:1r') }
            @{ Name='eu.holding.local'; NetBios='EU'; Prefix='EU'; Users=1800; Comps=1200; Dcs=@('EU-Frankfurt:2', 'EU-Berlin:1', 'EU-Paris:1', 'EU-Madrid:1', 'EU-Warsaw:1r', 'EU-Prague:1') }
            @{ Name='asia.holding.local'; NetBios='ASIA'; Prefix='AS'; Users=1400; Comps=900; Dcs=@('AS-Tokyo:2', 'AS-Seoul:1', 'AS-Bangkok:1', 'AS-Jakarta:1', 'AS-Manila:1') }
            @{ Name='us.holding.local'; NetBios='US'; Prefix='US'; Users=700; Comps=450; Dcs=@('US-Dallas:2', 'US-NewYork:1', 'US-Chicago:1') }
            @{ Name='dmz.holding.local'; NetBios='DMZ'; Prefix='DZ'; Users=0; Comps=0; Dcs=@() }
            @{ Name='retail.local'; NetBios='RETAIL'; Prefix='RT'; Users=300; Comps=200; Dcs=@('SG-HQ:2', 'AS-Tokyo:1') }
            @{ Name='shop.retail.local'; NetBios='SHOP'; Prefix='SH'; Users=900; Comps=700; Dcs=@('AS-Bangkok:1', 'AS-KualaLumpur:1', 'AS-Hanoi:1') }
        )
        Unreachable = @('dmz.holding.local')
        Down        = @('EU-DC05')
        Fail        = @{ 'RU-DC05' = 7; 'AS-DC04' = 2; 'RT-DC03' = 3 }
        NoRepl      = @('US-DC03')
        Rename      = @{ 'RT-DC03' = 'DC01'; 'SH-DC02' = 'DC01' }
        OldOs       = @{ 'RU-DC05' = 'Windows Server 2012 R2 Standard'; 'US-DC04' = 'Windows Server 2016 Standard' }
        OutsideIp   = @{ 'AS-DC05' = '10.250.0.15' }
        ReplicaSkip = @('US-DC04')
        ExtTrusts   =
        @(
            @('holding.local', 'partner.com', 'BiDirectional', $true, $false, $false),
            @('holding.local', 'audit.example', 'Inbound', $true, $true, $false, $true),
            @('eu.holding.local', 'legacy-eu.local', 'Outbound', $false, $false, $true),
            @('shop.retail.local', 'pos-vendor.local', 'BiDirectional', $false, $true, $false)
        )
        Forests     = @{ 'partner.com' = @('partner.com', 'kz.partner.com') }
        Pki         = 'two-tier'
        Exchange    = $true
        Sccm        = $true
        Dhcp        = @('dhcp01.holding.local', 'dhcp-eu.eu.holding.local', 'dhcp-ru.ru.holding.local', 'hq-dc01.holding.local')
    }
}

#endregion Конфигурация

#region Функции

# Функция создаёт объект с заданными свойствами
function New-Stub
{
    param([hashtable]$Property)
    [pscustomobject]$Property
}

# Функция возвращает DN домена по его DNS-имени
function Get-StubDn
{
    param([string]$Name)
    'DC={0}' -f ($Name -replace '\.', ',DC=')
}

# Функция возвращает DNS-имя домена по DN объекта
function Get-StubDomainOf
{
    param([string]$Dn)
    @($Dn -split ',' | Where-Object { $_ -like 'DC=*' } | ForEach-Object { $_.Substring(3) }) -join '.'
}

# Функция бросает ошибку, если домен из модели недоступен
function Assert-StubReachable
{
    param([string]$Server)
    if ($StubModel.Unreachable -contains $Server) { throw "Сервер $Server не отвечает" }
}

# Функция возвращает домен модели по имени домена или DC: hq-dc01.holding.local сводится к holding.local
function Get-StubDomain
{
    param([string]$Server)
    if (-not $Server) { $Server = $StubModel.Forest }
    Assert-StubReachable $Server
    if ($StubModel.Domains.Contains($Server)) { return $StubModel.Domains[$Server] }
    $suffix = $Server -replace '^[^.]+\.'
    if ($StubModel.Domains.Contains($suffix)) { return $StubModel.Domains[$suffix] }
    throw "Домен $Server не найден"
}

# Функция возвращает момент входа несколько дней назад в формате LastLogonTimestamp
function Get-StubLogon
{
    param([int]$DaysAgo)
    $StubModel.Now.AddDays(-$DaysAgo).AddMinutes(-$StubModel.Rnd.Next(0, 1440)).ToFileTime()
}

# Функция возвращает GUID из генератора модели, чтобы данные повторялись от запуска к запуску
function New-StubGuid
{
    $bytes = [byte[]]::new(16)
    $StubModel.Rnd.NextBytes($bytes)
    [guid]::new($bytes).ToString().ToUpper()
}

# Функция возвращает OperatingSystemVersion по названию ОС, как его пишет Windows
function Get-StubOsVersion
{
    param([string]$Os)
    $builds =
        @('2025', '10.0 (26100)'), @('2022', '10.0 (20348)'), @('2019', '10.0 (17763)'), @('2016', '10.0 (14393)'),
        @('2012 R2', '6.3 (9600)'), @('Windows 7', '6.1 (7601)'), @('Windows 10', '10.0 (19045)'), @('Windows 11', '10.0 (26100)')
    foreach ($b in $builds)
    {
        if ($Os -like "*$($b[0])*") { return $b[1] }
    }
    ''
}

# Функция регистрирует объект для обхода групп: класс, имя вида ДОМЕН\логин и участники
function Add-StubObject
{
    param(
        [string]$Dn, [string]$Class, [string]$Principal, [string[]]$Member,
        [string]$Sid, [int]$Primary, [switch]$Disabled
    )
    $uac = if ($Disabled) { 514 } else { 512 }
    $StubModel.Objects[$Dn] =
    @{
        objectClass = $Class
        Principal   = $Principal
        member      = @($Member | Where-Object { $_ })
        Sid         = $Sid
        Primary     = $Primary
        Uac         = $uac
    }
}

# Функция добавляет ссылку GPO на контейнер: opt 1 — ссылка отключена, 2 — принудительная
function Add-StubLink
{
    param($Domain, [string]$Target, [string]$Guid, [int]$Opt)
    if (-not $Domain.Links.ContainsKey($Target)) { $Domain.Links[$Target] = [System.Collections.Generic.List[string]]::new() }
    $Domain.Links[$Target].Add(('[LDAP://cn={{{0}}},cn=policies,cn=system,{1};{2}]' -f $Guid, $Domain.Dn, $Opt))
}

# Функция создаёт сертификат CA в памяти, без хранилища сертификатов: самоподписанный или выданный Issuer
function New-StubCert
{
    param([string]$Subject, [int]$Days, $Issuer)
    $hash = [System.Security.Cryptography.HashAlgorithmName]::SHA256
    $padding = [System.Security.Cryptography.RSASignaturePadding]::Pkcs1
    $rsa = [System.Security.Cryptography.RSA]::Create(2048)
    $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new("CN=$Subject", $rsa, $hash, $padding)
    $basic = [System.Security.Cryptography.X509Certificates.X509BasicConstraintsExtension]::new($true, $false, 0, $true)
    $request.CertificateExtensions.Add($basic)
    $from = [DateTimeOffset]::Now.AddYears(-3)
    $to = [DateTimeOffset]::Now.AddDays($Days)
    if ($null -eq $Issuer) { return $request.CreateSelfSigned($from, $to) }

    $serial = [byte[]]::new(8)
    $StubModel.Rnd.NextBytes($serial)
    $request.Create($Issuer, $from, $to, $serial)
}

#endregion Функции

#region Построение модели

# Функция строит сайты, подсети и связи сайтов
function Add-StubSites
{
    param([hashtable]$Spec)
    $m = $StubModel
    $i = 0
    foreach ($s in $Spec.Sites)
    {
        $i++
        $m.SiteIndex[$s[0]] = $i
        $m.Sites.Add(@{ Name=$s[0]; GpLink=$null })
        for ($k = 0; $k -lt $s[2]; $k++)
        {
            $m.Subnets.Add(@{ Name=('10.{0}.{1}.0/24' -f $i, $k); Site=$s[0] })
        }
        if ($s[1])
        {
            $cost = if ($s[1] -eq $Spec.Sites[0][0]) { 100 } else { 50 }
            $m.Links.Add(@{ Name=('{0}-{1}' -f $s[1], $s[0]); Cost=$cost; Freq=180; Sites=@($s[1], $s[0]) })
        }
    }
    foreach ($l in @($Spec['ExtraLinks'] | Where-Object { $_ }))
    {
        $m.Links.Add(@{ Name=('{0}-{1}' -f $l[0], $l[1]); Cost=$l[2]; Freq=$l[3]; Sites=@($l[0], $l[1]) })
    }
    foreach ($l in @($Spec['MultiLinks'] | Where-Object { $_ }))
    {
        $m.Links.Add(@{ Name=$l[0]; Cost=150; Freq=60; Sites=@($l | Select-Object -Skip 1) })
    }
    foreach ($net in @($Spec['Orphans'] | Where-Object { $_ }))
    {
        $m.Subnets.Add(@{ Name=$net; Site='' })
    }
}

# Функция строит контроллеры домена и их учётки компьютеров
function Add-StubDcs
{
    param([hashtable]$Spec, $Domain, [string[]]$DcSpec)
    $m = $StubModel
    $osList = 'Windows Server 2022 Datacenter', 'Windows Server 2019 Datacenter', 'Windows Server 2025 Datacenter', 'Windows Server 2022 Standard'
    $n = 0
    foreach ($item in $DcSpec)
    {
        $site, $count = $item -split ':'
        $rodc = $count -like '*r'
        for ($k = 0; $k -lt [int]($count -replace 'r'); $k++)
        {
            $n++
            # Исходное имя — ключ описания компании; короткое имя может повторять DC другого домена
            $orig = '{0}-DC{1:D2}' -f $Domain.Prefix, $n
            $short = $orig
            if ($Spec['Rename'] -and $Spec.Rename.ContainsKey($orig)) { $short = $Spec.Rename[$orig] }
            $os = $osList[($n + $Domain.Name.Length) % 4]
            if ($Spec['OldOs'] -and $Spec.OldOs.ContainsKey($orig)) { $os = $Spec.OldOs[$orig] }
            $ip = '10.{0}.0.{1}' -f $m.SiteIndex[$site], (10 + $m.Dcs.Count)
            if ($Spec['OutsideIp'] -and $Spec.OutsideIp.ContainsKey($orig)) { $ip = $Spec.OutsideIp[$orig] }
            $dc =
            @{
                Orig   = $orig
                Short  = $short
                Host   = '{0}.{1}' -f $short.ToLower(), $Domain.Name
                Domain = $Domain.Name
                Site   = $site
                OS     = $os
                IP     = $ip
                GC     = $n -le 2 -or $Domain.Name -eq $m.Forest
                RODC   = $rodc
            }
            $m.Dcs.Add($dc)
            $Domain.Dcs.Add($dc)
            $computer = @{ DistinguishedName="CN=$short,OU=Domain Controllers,$($Domain.Dn)"; Name=$short; Enabled=$true }
            $computer += @{ LastLogonTimestamp=(Get-StubLogon 1); whenCreated=(Get-Date).AddYears(-3) }
            $computer += @{ OperatingSystem=$os; OperatingSystemVersion=(Get-StubOsVersion $os); objectClass='computer' }
            $Domain.Comps.Add((New-Stub $computer))
        }
    }
}

# Функция строит соединения репликации: кольцо внутри сайта и мосты между связанными сайтами
function Add-StubConnections
{
    $m = $StubModel
    $bySite = [ordered]@{}
    foreach ($dc in $m.Dcs)
    {
        if (-not $bySite.Contains($dc.Site)) { $bySite[$dc.Site] = [System.Collections.Generic.List[object]]::new() }
        $bySite[$dc.Site].Add($dc)
    }
    foreach ($list in $bySite.Values)
    {
        if ($list.Count -lt 2) { continue }
        for ($i = 0; $i -lt $list.Count; $i++)
        {
            $next = $list[($i + 1) % $list.Count]
            $m.Conns.Add(@($list[$i], $next))
            if ($list.Count -gt 2 -or $i -eq 0) { $m.Conns.Add(@($next, $list[$i])) }
        }
    }
    foreach ($l in $m.Links)
    {
        $sites = @($l.Sites | Where-Object { $bySite.Contains($_) })
        for ($i = 1; $i -lt $sites.Count; $i++)
        {
            $a = $bySite[$sites[0]][0]
            $b = $bySite[$sites[$i]][0]
            $m.Conns.Add(@($a, $b))
            $m.Conns.Add(@($b, $a))
        }
    }
}

# Функция строит OU домена: компания, города, служебные OU и старая пустая ветка
function Add-StubOus
{
    param([hashtable]$Spec, $Domain, [string[]]$Cities)
    $dn = $Domain.Dn
    $company = "OU=$($Spec.Company),$dn"
    $ous = $Domain.Ous
    $ous.Add(@{ Dn="OU=Domain Controllers,$dn"; Name='Domain Controllers'; Options=0 })
    $ous.Add(@{ Dn=$company; Name=$Spec.Company; Options=0 })
    foreach ($name in 'Admins', 'Service Accounts', 'Groups', 'Disabled')
    {
        $options = if ($name -eq 'Admins') { 1 } else { 0 }
        $ous.Add(@{ Dn="OU=$name,$company"; Name=$name; Options=$options })
    }
    $ous.Add(@{ Dn="OU=Old Projects,$dn"; Name='Old Projects'; Options=0 })
    $ous.Add(@{ Dn="OU=Archive 2019,OU=Old Projects,$dn"; Name='Archive 2019'; Options=0 })

    $first = $true
    foreach ($city in $Cities)
    {
        $cityDn = "OU=$city,$company"
        $ous.Add(@{ Dn=$cityDn; Name=$city; Options=0 })
        $ous.Add(@{ Dn="OU=Users,$cityDn"; Name='Users'; Options=0 })
        $ous.Add(@{ Dn="OU=Computers,$cityDn"; Name='Computers'; Options=0 })
        if ($first)
        {
            # Серверы только в главном городе, с блокировкой наследования
            $ous.Add(@{ Dn="OU=Servers,$cityDn"; Name='Servers'; Options=1 })
            $ous.Add(@{ Dn="OU=SQL,OU=Servers,$cityDn"; Name='SQL'; Options=0 })
            $ous.Add(@{ Dn="OU=RDS,OU=Servers,$cityDn"; Name='RDS'; Options=0 })
            $first = $false
        }
    }
}

# Функция возвращает уникальный в домене логин вида имя.фамилия
function New-StubLogin
{
    param($Domain)
    $rnd = $StubModel.Rnd
    $login = '{0}.{1}' -f $StubFirst[$rnd.Next($StubFirst.Count)], $StubLast[$rnd.Next($StubLast.Count)]
    $base = $login
    $k = 1
    while ($Domain.Logins.ContainsKey($login))
    {
        $k++
        $login = "$base$k"
    }
    $Domain.Logins[$login] = $true
    $login
}

# Функция добавляет учётку пользователя
function Add-StubUser
{
    param($Domain, [string]$Login, [string]$Parent, [int]$Rid, [bool]$Enabled, $Logon, [datetime]$Created, [bool]$NoExpire)
    $user = @{ DistinguishedName="CN=$Login,$Parent"; SamAccountName=$Login; SID="$($Domain.Sid)-$Rid"; Enabled=$Enabled }
    $user += @{ LastLogonTimestamp=$Logon; whenCreated=$Created; PasswordNeverExpires=$NoExpire }
    $Domain.Users.Add((New-Stub $user))
}

# Функция строит пользователей: активные, давно не входившие, отключённые, служебные и встроенные
function Add-StubUsers
{
    param([hashtable]$Spec, $Domain, [string[]]$Cities, [int]$Count)
    $rnd = $StubModel.Rnd
    $dn = $Domain.Dn
    $nb = $Domain.NetBios
    $company = "OU=$($Spec.Company),$dn"
    $now = $StubModel.Now
    $old = $now.AddYears(-6)
    Add-StubUser $Domain 'Administrator' "CN=Users,$dn" 500 $true (Get-StubLogon 40) $old $true
    Add-StubUser $Domain 'Guest' "CN=Users,$dn" 501 $false $null $old $true
    Add-StubUser $Domain 'krbtgt' "CN=Users,$dn" 502 $false $null $old $false
    Add-StubObject "CN=Administrator,CN=Users,$dn" 'user' "$nb\Administrator" @()

    # Доли: 8 % отключены, 9 % давно не входили, 2 % ни разу не входили, 1 % новые
    $rid = 1100
    for ($i = 0; $i -lt $Count; $i++)
    {
        $rid++
        $login = New-StubLogin $Domain
        $parent = 'OU=Users,OU={0},{1}' -f $Cities[$i % $Cities.Count], $company
        $roll = $rnd.NextDouble()
        $enabled = $roll -ge 0.08
        $logon = $now.AddDays(-$rnd.Next(0, 25)).ToFileTime()
        $created = $now.AddDays(-$rnd.Next(120, 3000))
        if (-not $enabled -and $rnd.NextDouble() -lt 0.7) { $parent = "OU=Disabled,$company" }
        if ($roll -ge 0.08 -and $roll -lt 0.17) { $logon = $now.AddDays(-$rnd.Next(95, 900)).ToFileTime() }
        if ($roll -ge 0.17 -and $roll -lt 0.19) { $logon = $null }
        if ($roll -ge 0.19 -and $roll -lt 0.2)
        {
            $logon = $null
            $created = $now.AddDays(-$rnd.Next(1, 20))
        }
        if ($enabled -and $rnd.NextDouble() -lt 0.006) { $parent = "CN=Users,$dn" }
        $noExpire = $enabled -and $rnd.NextDouble() -lt 0.015
        $user =
        [pscustomobject] `
        @{
            DistinguishedName    = "CN=$login,$parent"
            SamAccountName       = $login
            SID                  = "$($Domain.Sid)-$rid"
            Enabled              = $enabled
            LastLogonTimestamp   = $logon
            whenCreated          = $created
            PasswordNeverExpires = $noExpire
        }
        $Domain.Users.Add($user)
    }

    $services = 'svc.backup', 'svc.sql', 'svc.scan', 'svc.web', 'svc.crm', 'svc.monitoring'
    foreach ($login in ($services | Select-Object -First ([math]::Max(2, [int]($Count / 300)))))
    {
        $rid++
        Add-StubUser $Domain $login "OU=Service Accounts,$company" $rid $true (Get-StubLogon 1) (Get-Date).AddYears(-4) $true
    }
    Add-StubObject "CN=svc.backup,OU=Service Accounts,$company" 'user' "$nb\svc.backup" @()

    # Старая служебная учётка с основной группой Domain Admins: в атрибуте member группы её нет
    if ($Domain.Name -eq $StubModel.Forest -and $StubModel.Domains.Count -gt 1)
    {
        $rid++
        Add-StubUser $Domain 'svc.legacy' "OU=Service Accounts,$company" $rid $true (Get-StubLogon 3) (Get-Date).AddYears(-9) $true
        Add-StubObject "CN=svc.legacy,OU=Service Accounts,$company" 'user' "$nb\svc.legacy" @() '' 512
    }
    foreach ($login in 'adm.ivanov', 'adm.lee', 'adm.schmidt')
    {
        $rid++
        Add-StubUser $Domain $login "OU=Admins,$company" $rid $true (Get-StubLogon 2) (Get-Date).AddYears(-2) $false
        Add-StubObject "CN=$login,OU=Admins,$company" 'user' "$nb\$login" @()
    }

    # Отключённый администратор остался в группах: в отчёте он не считается
    $rid++
    Add-StubUser $Domain 'adm.old' "OU=Admins,$company" $rid $false $StubModel.Now.AddDays(-400).ToFileTime() (Get-Date).AddYears(-6) $false
    Add-StubObject "CN=adm.old,OU=Admins,$company" 'user' "$nb\adm.old" @() -Disabled
}

# Функция строит компьютеры: рабочие станции по городам и серверы главного города
function Add-StubComputers
{
    param([hashtable]$Spec, $Domain, [string[]]$Cities, [int]$Count)
    $rnd = $StubModel.Rnd
    $dn = $Domain.Dn
    $company = "OU=$($Spec.Company),$dn"
    $wks =
        @('Windows 11 Enterprise', 52, '10.0 (26100)'), @('Windows 11 Enterprise', 8, '10.0 (22631)'),
        @('Windows 10 Enterprise', 22, '10.0 (19045)'), @('Windows 10 Enterprise LTSC', 3, '10.0 (17763)'),
        @('Windows 10 Enterprise 2016 LTSB', 1, '10.0 (14393)'), @('Windows 7 Professional', 1, '6.1 (7601)'),
        @('Mac OS X', 3, '')
    if ($Domain.NetBios -eq 'RU') { $wks += @('REDOS', 8, ''), @('Astra Linux Special Edition', 4, '') }
    $srv =
        'Windows Server 2022 Standard', 'Windows Server 2019 Standard', 'Windows Server 2016 Standard',
        'Windows Server 2012 R2 Standard', 'Windows Server 2025 Standard'
    $total = 0
    foreach ($w in $wks)
    {
        $total += $w[1]
    }
    $servers = [math]::Max(3, [int]($Count / 12))
    $now = $StubModel.Now

    for ($i = 0; $i -lt $Count; $i++)
    {
        $roll = $rnd.NextDouble()
        $enabled = $roll -ge 0.05
        $logon = $now.AddDays(-$rnd.Next(0, 10)).ToFileTime()
        if ($roll -ge 0.05 -and $roll -lt 0.12) { $logon = $now.AddDays(-$rnd.Next(95, 700)).ToFileTime() }
        if ($i -lt $servers)
        {
            $name = '{0}-SRV{1:D3}' -f $Domain.Prefix, ($i + 1)
            $os = $srv[$rnd.Next(0, 5)]
            if ($rnd.NextDouble() -lt 0.6) { $os = $srv[$i % 2] }
            $ver = Get-StubOsVersion $os
            $sub = @('', 'OU=SQL,', 'OU=RDS,')[$i % 3]
            $parent = '{0}OU=Servers,OU={1},{2}' -f $sub, $Cities[0], $company
        }
        else
        {
            $name = '{0}-WS{1:D4}' -f $Domain.Prefix, ($i + 1)
            $pick = $rnd.Next(0, $total)
            $os = ''
            $ver = ''
            foreach ($w in $wks)
            {
                $pick -= $w[1]
                if ($pick -lt 0)
                {
                    $os = $w[0]
                    $ver = $w[2]
                    break
                }
            }
            $parent = 'OU=Computers,OU={0},{1}' -f $Cities[$i % $Cities.Count], $company
        }
        if ($rnd.NextDouble() -lt 0.008) { $parent = "CN=Computers,$dn" }
        $computer =
        [pscustomobject] `
        @{
            DistinguishedName      = "CN=$name,$parent"
            Name                   = $name
            Enabled                = $enabled
            LastLogonTimestamp     = $logon
            whenCreated            = $now.AddDays(-$rnd.Next(100, 2500))
            OperatingSystem        = $os
            OperatingSystemVersion = $ver
            objectClass            = 'computer'
        }
        $Domain.Comps.Add($computer)
    }

    # Управляемые учётки служб: поиск по классу computer без фильтра вернул бы их вместе с компьютерами
    foreach ($svc in 'gmsa-sql', 'gmsa-web')
    {
        $gmsa =
        [pscustomobject] `
        @{
            DistinguishedName      = "CN=$svc,CN=Managed Service Accounts,$dn"
            Name                   = "$svc`$"
            Enabled                = $true
            LastLogonTimestamp     = $now.ToFileTime()
            whenCreated            = $now.AddDays(-400)
            OperatingSystem        = $null
            OperatingSystemVersion = $null
            objectClass            = 'msDS-GroupManagedServiceAccount'
        }
        $Domain.Comps.Add($gmsa)
    }
}

# Функция строит группы домена и привилегированные группы с вложенностью
function Add-StubGroups
{
    param([hashtable]$Spec, $Domain, [int]$Count)
    $m = $StubModel
    $dn = $Domain.Dn
    $nb = $Domain.NetBios
    $company = "OU=$($Spec.Company),$dn"
    $rootDn = Get-StubDn $m.Forest
    $rootNb = $m.Domains[$m.Forest].NetBios
    for ($i = 1; $i -le $Count; $i++)
    {
        $Domain.Groups.Add(('CN=GRP-{0:D3},OU=Groups,{1}' -f $i, $company))
    }

    $admins = "CN=Administrators,CN=Builtin,$dn"
    $domainAdmins = "CN=Domain Admins,CN=Users,$dn"
    $tier0 = "CN=GRP-Tier0-Admins,OU=Admins,$company"
    $helpdesk = "CN=GRP-Helpdesk-Admins,OU=Admins,$company"
    $fsp = "CN=ForeignSecurityPrincipals,$dn"
    $Domain.Priv['S-1-5-32-544'] = $admins
    $Domain.Priv["$($Domain.Sid)-512"] = $domainAdmins
    foreach ($g in @(@('548', 'Account Operators'), @('549', 'Server Operators'), @('551', 'Backup Operators'), @('550', 'Print Operators')))
    {
        $gDn = "CN=$($g[1]),CN=Builtin,$dn"
        $Domain.Priv["S-1-5-32-$($g[0])"] = $gDn
        $Domain.Groups.Add($gDn)
        Add-StubObject $gDn 'group' "BUILTIN\$($g[1])" @()
    }
    foreach ($gDn in $admins, $domainAdmins, $tier0, $helpdesk)
    {
        $Domain.Groups.Add($gDn)
    }

    # Administrators содержит Domain Admins и Enterprise Admins корня леса, как в настоящем AD
    Add-StubObject $admins 'group' 'BUILTIN\Administrators' @($domainAdmins, "CN=Administrator,CN=Users,$dn", "CN=Enterprise Admins,CN=Users,$rootDn")
    Add-StubObject $domainAdmins 'group' "$nb\Domain Admins" @("CN=Administrator,CN=Users,$dn", $tier0, "CN=adm.old,OU=Admins,$company") "$($Domain.Sid)-512"
    Add-StubObject $tier0 'group' "$nb\GRP-Tier0-Admins" @("CN=adm.ivanov,OU=Admins,$company", $helpdesk)
    Add-StubObject $helpdesk 'group' "$nb\GRP-Helpdesk-Admins" @("CN=adm.lee,OU=Admins,$company")
    Add-StubObject "CN=Backup Operators,CN=Builtin,$dn" 'group' 'BUILTIN\Backup Operators' @("CN=svc.backup,OU=Service Accounts,$company")
    if ($Domain.Name -ne $m.Forest) { return }

    $enterprise = "CN=Enterprise Admins,CN=Users,$dn"
    $schema = "CN=Schema Admins,CN=Users,$dn"
    $Domain.Priv["$($Domain.Sid)-519"] = $enterprise
    $Domain.Priv["$($Domain.Sid)-518"] = $schema
    $Domain.Groups.Add($enterprise)
    $Domain.Groups.Add($schema)
    Add-StubObject $enterprise 'group' "$rootNb\Enterprise Admins" @("CN=Administrator,CN=Users,$dn", "CN=adm.ivanov,OU=Admins,$company") "$($Domain.Sid)-519"
    Add-StubObject $schema 'group' "$rootNb\Schema Admins" @() "$($Domain.Sid)-518"
    Add-StubObject "CN=Print Operators,CN=Builtin,$dn" 'group' 'BUILTIN\Print Operators' @("CN=S-1-5-11,$fsp")
    if ($m.Domains.Count -lt 2) { return }

    # В холдинге Tier0 собирает сложные случаи: другой домен леса, недоступный домен, другой лес
    # Helpdesk вложена в Tier0, а Tier0 — в Helpdesk: такая ошибка встречается в живых доменах
    $euAdmin = 'CN=adm.schmidt,OU=Admins,OU={0},{1}' -f $Spec.Company, (Get-StubDn "eu.$($m.Forest)")
    $dmzAdmin = 'CN=adm.dmz,CN=Users,{0}' -f (Get-StubDn "dmz.$($m.Forest)")
    $foreign = "CN=S-1-5-21-3623811015-3361044348-30300820-1107,$fsp"
    Add-StubObject $tier0 'group' "$nb\GRP-Tier0-Admins" @("CN=adm.ivanov,OU=Admins,$company", $helpdesk, $euAdmin, $foreign, $dmzAdmin)
    Add-StubObject $helpdesk 'group' "$nb\GRP-Helpdesk-Admins" @("CN=adm.lee,OU=Admins,$company", $tier0)
}

# Функция строит групповые политики и их ссылки на домен, OU и сайты
function Add-StubGpos
{
    param([hashtable]$Spec, $Domain, [string[]]$Cities)
    $rnd = $StubModel.Rnd
    $dn = $Domain.Dn
    $company = "OU=$($Spec.Company),$dn"
    $hub = $Cities[0]
    $cityOu =
    {
        param([string]$Kind, [string[]]$List)
        foreach ($c in $List)
        {
            , @("OU=$Kind,OU=$c,$company", 0)
        }
    }

    # Политика: имя, flags (0 вся, 1 только компьютер, 2 только пользователь, 3 отключена), ссылки: цель и opt
    $plan =
    @(
        @('Default Domain Policy', 0, @(, @($dn, 0))),
        @('Default Domain Controllers Policy', 1, @(, @("OU=Domain Controllers,$dn", 0))),
        @('SEC - Workstation Baseline', 1, @(& $cityOu 'Computers' $Cities)),
        @('SEC - Server Baseline', 1, @(, @("OU=Servers,OU=$hub,$company", 0))),
        @('SEC - Admin Restrictions', 0, @(, @("OU=Admins,$company", 2))),
        @('CMP - LAPS', 1, @(, @($company, 0))),
        @('CMP - BitLocker', 1, @(@(& $cityOu 'Computers' @($Cities | Select-Object -Skip 1 -First 2)) + @(, @("OU=Computers,OU=$hub,$company", 1)))),
        @('CMP - Windows Update Ring 1', 1, @(& $cityOu 'Computers' @($hub))),
        @('CMP - Windows Update Ring 2', 1, @(& $cityOu 'Computers' @($Cities | Select-Object -Skip 1))),
        @('CMP - SQL Hardening', 1, @(, @("OU=SQL,OU=Servers,OU=$hub,$company", 0))),
        @('CMP - RDS Session Limits', 0, @(, @("OU=RDS,OU=Servers,OU=$hub,$company", 0))),
        @('USR - Drive Mapping', 2, @(& $cityOu 'Users' $Cities)),
        @('USR - Office Settings', 2, @(, @($company, 0))),
        @('USR - Desktop Wallpaper', 2, @(, @($company, 0))),
        @('OLD - Proxy Settings 2018', 0, @()),
        @('OLD - IE11 Settings', 0, @()),
        @('TMP - Pilot Edge Policy', 3, @())
    )
    foreach ($p in $plan)
    {
        $guid = New-StubGuid
        $version = if ($p[0] -like 'TMP*') { 0 } else { $rnd.Next(1, 40) + 65536 * $rnd.Next(0, 12) }
        $gpo = @{ Name="{$guid}"; displayName=$p[0]; flags=$p[1]; versionNumber=$version; whenChanged=(Get-Date).AddDays(-$rnd.Next(5, 1500)) }
        $Domain.Gpos.Add((New-Stub $gpo))
        foreach ($link in $p[2])
        {
            Add-StubLink $Domain $link[0] $guid $link[1]
        }
    }

    # Политика сайта хранится в корневом домене леса, привязана с принуждением
    $site = $StubModel.Sites | Where-Object { $_.Name -like 'AS-*' } | Select-Object -First 1
    if ($Domain.Name -eq $StubModel.Forest -and $site)
    {
        $guid = New-StubGuid
        $Domain.Gpos.Add((New-Stub @{ Name="{$guid}"; displayName='SITE - Proxy APAC'; flags=0; versionNumber=12; whenChanged=(Get-Date).AddDays(-60) }))
        $site.GpLink = '[LDAP://cn={{{0}}},cn=policies,cn=system,{1};2]' -f $guid, $dn
    }
}

# Функция строит сервисы леса: PKI, Exchange, SCCM и DHCP
function Add-StubServices
{
    param([hashtable]$Spec)
    $m = $StubModel
    $company = $Spec.Company.ToUpper()
    $m.Templates =
        'User', 'Machine', 'DomainController', 'WebServer', 'SubCA', 'Administrator', 'EFSRecovery',
        'KerberosAuthentication', 'DirectoryEmailReplication', "$($Spec.Company)-Workstation", "$($Spec.Company)-Server",
        "$($Spec.Company)-WiFi", "$($Spec.Company)-VPN", "$($Spec.Company)-CodeSigning", "$($Spec.Company)-SmartCard"

    if ($Spec.Pki -eq 'single')
    {
        # Корпоративный корневой CA выдаёт сертификаты сам: он есть в обоих контейнерах
        $cert = New-StubCert "$company-CA" 2500 $null
        $m.Issuing.Add(@{ Name="$company-CA"; Host="ca01.$($m.Forest)"; Cert=$cert.RawData; Templates=@('User', 'Machine', 'WebServer', 'DomainController') })
        $m.RootCas.Add(@{ Name="$company-CA"; Certs=@(, $cert.RawData) })
    }
    if ($Spec.Pki -eq 'two-tier')
    {
        $root = New-StubCert "$company-ROOT-CA" 3650 $null

        # Корневой CA продлён: в AD рядом с действующим сертификатом лежит истёкший, и он идёт первым
        $oldRoot = New-StubCert "$company-ROOT-CA" -30 $null
        $sub1 = New-StubCert "$company-SUB-CA1" 120 $root

        # У второго выдающего CA длинное имя, как часто бывает в живых доменах: на схеме оно переносится
        $sub2Name = "$($Spec.Company) Enterprise Issuing Certification Authority 2"
        $sub2 = New-StubCert $sub2Name 1500 $root
        $m.RootCas.Add(@{ Name="$company-ROOT-CA"; Certs=@($oldRoot.RawData, $root.RawData) })
        $m.Issuing.Add(@{ Name="$company-SUB-CA1"; Host="pki01.$($m.Forest)"; Cert=$sub1.RawData; Templates=@($m.Templates | Select-Object -First 9) })
        $m.Issuing.Add(@{ Name=$sub2Name; Host="pki02.$($m.Forest)"; Cert=$sub2.RawData; Templates=@($m.Templates | Select-Object -Skip 4) })
    }

    if ($Spec['Exchange'])
    {
        $m.Exchange = @{ Org=$Spec.Company; Dags=@('DAG01'); Dbs=24; Servers=[System.Collections.Generic.List[hashtable]]::new() }
        for ($i = 1; $i -le 4; $i++)
        {
            $m.Exchange.Servers.Add(@{ Name="EXCH0$i"; Version='Version 15.2 (Build 1544.4)'; Site='SG-HQ'; Dag='DAG01'; Roles=38 })
        }
        $m.Exchange.Servers.Add(@{ Name='EXCH-EU01'; Version='Version 15.1 (Build 2507.6)'; Site='EU-Frankfurt'; Dag=$null; Roles=54 })
    }
    if ($Spec['Sccm']) { $m.Sccm = @{ Code='HQ1'; Host="sccm01.$($m.Forest)"; Version='5.00.9122.1000' } }
    $m.Dhcp = @($Spec.Dhcp)
}

# Функция добавляет пару доверий внутри леса
function Add-StubIntraTrust
{
    param($A, $B)
    $A.Trusts.Add(@{ Target=$B.Name; Direction='BiDirectional'; Type='Uplevel'; Forest=$false; Intra=$true; Selective=$false; Quarantine=$false })
    $B.Trusts.Add(@{ Target=$A.Name; Direction='BiDirectional'; Type='Uplevel'; Forest=$false; Intra=$true; Selective=$false; Quarantine=$false })
}

# Функция строит модель леса по описанию компании и делает её текущей для заглушек
function Set-StubForest
{
    param([ValidateSet('Small', 'Big')][string]$Company)
    $spec = $StubProfiles[$Company]
    $script:StubModel =
    @{
        Rnd         = [System.Random]::new(42)
        Now         = Get-Date
        Forest      = $spec.Forest
        RecycleBin  = $spec.RecycleBin
        Domains     = [ordered]@{}
        Unreachable = @($spec['Unreachable'] | Where-Object { $_ })
        Down        = @($spec['Down'] | Where-Object { $_ })
        NoRepl      = @($spec['NoRepl'] | Where-Object { $_ })
        Fail        = @{}
        ReplicaSkip = @($spec['ReplicaSkip'] | Where-Object { $_ })
        NoTrusts    = @()
        Forests     = @{}
        Sites       = [System.Collections.Generic.List[hashtable]]::new()
        SiteIndex   = @{}
        Subnets     = [System.Collections.Generic.List[hashtable]]::new()
        Links       = [System.Collections.Generic.List[hashtable]]::new()
        Dcs         = [System.Collections.Generic.List[hashtable]]::new()
        Conns       = [System.Collections.Generic.List[object]]::new()
        Objects     = @{}
        Issuing     = [System.Collections.Generic.List[hashtable]]::new()
        RootCas     = [System.Collections.Generic.List[hashtable]]::new()
        Templates   = @()
        Exchange    = $null
        Sccm        = $null
        Dhcp        = @()
    }
    $m = $script:StubModel
    if ($spec['Fail']) { $m.Fail = $spec.Fail }
    if ($spec['Forests']) { $m.Forests = $spec.Forests }
    Add-StubSites $spec

    # Сначала все домены, потом их содержимое: группам корня нужны имена других доменов
    $k = 0
    foreach ($d in $spec.Domains)
    {
        $k++
        $parent = $d.Name -replace '^[^.]+\.'
        $domain =
        @{
            Name    = $d.Name
            NetBios = $d.NetBios
            Prefix  = $d.Prefix
            Dn      = Get-StubDn $d.Name
            Sid     = "S-1-5-21-1000-2000-$k"
            Parent  = $null
            Users   = [System.Collections.Generic.List[object]]::new()
            Comps   = [System.Collections.Generic.List[object]]::new()
            Groups  = [System.Collections.Generic.List[string]]::new()
            Ous     = [System.Collections.Generic.List[hashtable]]::new()
            Gpos    = [System.Collections.Generic.List[object]]::new()
            Links   = @{}
            Dcs     = [System.Collections.Generic.List[hashtable]]::new()
            Trusts  = [System.Collections.Generic.List[hashtable]]::new()
            Priv    = @{}
            Logins  = @{}
        }
        if (@($spec.Domains | Where-Object { $_.Name -eq $parent }).Count) { $domain.Parent = $parent }
        $m.Domains[$d.Name] = $domain
    }
    foreach ($d in $spec.Domains)
    {
        $domain = $m.Domains[$d.Name]
        $cities = @($d.Dcs | ForEach-Object { ($_ -split ':')[0] -replace '^[A-Z]+-' } | Select-Object -Unique)
        if (-not $cities.Count) { $cities = @('Perimeter') }
        Add-StubDcs $spec $domain $d.Dcs
        Add-StubOus $spec $domain $cities
        Add-StubUsers $spec $domain $cities $d.Users
        Add-StubComputers $spec $domain $cities $d.Comps
        Add-StubGroups $spec $domain ([int]($d.Users / 8))
        Add-StubGpos $spec $domain $cities
    }

    # Доверия внутри леса: родитель и потомок, корни деревьев с корнем леса; затем внешние
    foreach ($domain in $m.Domains.Values)
    {
        if ($domain.Parent) { Add-StubIntraTrust $m.Domains[$domain.Parent] $domain }
        elseif ($domain.Name -ne $m.Forest) { Add-StubIntraTrust $m.Domains[$m.Forest] $domain }
    }
    foreach ($t in @($spec['ExtTrusts'] | Where-Object { $_ }))
    {
        $sidHistory = $t.Count -gt 6 -and $t[6]
        $m.Domains[$t[0]].Trusts.Add(@{ Target=$t[1]; Direction=$t[2]; Type='Uplevel'; Forest=$t[3]; Intra=$false; Selective=$t[4]; Quarantine=$t[5]; SidHistory=$sidHistory })
    }

    Add-StubConnections
    Add-StubServices $spec
}

#endregion Построение модели

#region Лес и домены

# Функция возвращает доверия домена; в доменах из NoTrusts они не читаются: так проверяется сбой посреди сбора домена
function Get-StubTrust
{
    param($Server, $Credential, $Filter)
    $d = Get-StubDomain $Server
    if ($StubModel.NoTrusts -contains $d.Name) { throw "Домен $($d.Name): отказано в доступе" }
    foreach ($t in $d.Trusts)
    {
        # Биты trustAttributes: 0x4 — карантин, 0x8 — лесное, 0x20 — внутри леса, 0x40 — SID History разрешена
        $attrs = 0
        if ($t.Quarantine) { $attrs += 0x4 }
        if ($t.Forest) { $attrs += 0x8 }
        if ($t.Intra) { $attrs += 0x20 }
        if ($t['SidHistory']) { $attrs += 0x40 }
        $trust =
        @{
            Target                  = $t.Target
            Direction               = $t.Direction
            TrustType               = $t.Type
            ForestTransitive        = $t.Forest
            IntraForest             = $t.Intra
            SelectiveAuthentication = $t.Selective
            SIDFilteringQuarantined = $t.Quarantine
            TrustAttributes         = $attrs
        }
        New-Stub $trust
    }
}

#endregion Лес и домены

#region Объекты

# Функция возвращает OU домена с их gPLink
function Get-StubOu
{
    param($Server, $Credential, $Filter, $Properties)
    $d = Get-StubDomain $Server
    foreach ($o in $d.Ous)
    {
        $gpLink = if ($d.Links.ContainsKey($o.Dn)) { $d.Links[$o.Dn] -join '' } else { $null }
        New-Stub @{ DistinguishedName=$o.Dn; Name=$o.Name; gPLink=$gpLink; gPOptions=$o.Options }
    }
}

#endregion Объекты

#region Репликация

# Функция возвращает DN объекта NTDS Settings контроллера
function Get-StubNtds
{
    param([hashtable]$Dc)
    'CN=NTDS Settings,CN={0},CN=Servers,CN={1},CN=Sites,CN=Configuration,{2}' -f $Dc.Short, $Dc.Site, (Get-StubDn $StubModel.Forest)
}

# Функция возвращает подсети с DN их сайта
function Get-StubSubnet
{
    param($Server, $Credential, $Filter)
    $cfg = 'CN=Configuration,{0}' -f (Get-StubDn $StubModel.Forest)
    foreach ($net in $StubModel.Subnets)
    {
        $site = if ($net.Site) { "CN=$($net.Site),CN=Sites,$cfg" } else { $null }
        New-Stub @{ Name=$net.Name; Site=$site }
    }
}

# Функция возвращает связи сайтов с DN входящих сайтов
function Get-StubSiteLink
{
    param($Server, $Credential, $Filter, $Properties)
    $cfg = 'CN=Configuration,{0}' -f (Get-StubDn $StubModel.Forest)
    foreach ($l in $StubModel.Links)
    {
        $sites = @($l.Sites | ForEach-Object { "CN=$_,CN=Sites,$cfg" })
        New-Stub @{ Name=$l.Name; Cost=$l.Cost; ReplicationFrequencyInMinutes=$l.Freq; SitesIncluded=$sites }
    }
}

# Заглушка Get-ReplFailure: недоступные DC, DC без прав на чтение репликации и DC с ошибками
function Get-ReplFailure
{
    param([string]$Server, [hashtable]$Cred)
    $dc = Get-StubDc $Server
    if ($StubModel.Down -contains $dc.Orig) { throw 'Сервер RPC недоступен' }
    if ($StubModel.NoRepl -contains $dc.Orig) { throw 'Отказано в доступе' }
    if ($StubModel.Fail.ContainsKey($dc.Orig)) { $StubModel.Fail[$dc.Orig] } else { 0 }
}

# Функция возвращает DC модели по DNS-имени
function Get-StubDc
{
    param([string]$HostName)
    @($StubModel.Dcs | Where-Object { $_.Host -eq $HostName })[0]
}

#endregion Репликация

#region Поиск в модели

# Функция отвечает на поиск в контейнере: сайты, GPO, разделы, PKI, Exchange, SCCM, DHCP
function Get-StubSearch
{
    param([string]$SearchBase, [string]$Filter)
    $m = $StubModel
    switch -Wildcard ($SearchBase)
    {
        'CN=Sites,*'
        {
            if ($Filter -like "*'server'*")
            {
                foreach ($dc in $m.Dcs)
                {
                    New-Stub @{ DistinguishedName=((Get-StubNtds $dc) -replace '^CN=NTDS Settings,'); dNSHostName=$dc.Host }
                }
                return
            }
            if ($Filter -like "*'nTDSDSA'*")
            {
                foreach ($dc in $m.Dcs)
                {
                    New-Stub @{ DistinguishedName=(Get-StubNtds $dc) }
                }
                return
            }
            foreach ($s in $m.Sites)
            {
                New-Stub @{ Name=$s.Name; gPLink=$s.GpLink }
            }
        }
        'CN=Policies,CN=System,*'
        {
            (Get-StubDomain (Get-StubDomainOf $SearchBase)).Gpos
        }
        'CN=System Management,*'
        {
            if (-not $m.Sccm -or (Get-StubDomainOf $SearchBase) -ne $m.Forest) { throw 'Контейнер не найден' }
            New-Stub @{ mSSMSMPName=@($m.Sccm.Host); mSSMSSiteCode=$m.Sccm.Code; mSSMSVersion=$m.Sccm.Version }
        }
        'CN=Partitions,*'
        {
            foreach ($d in $m.Domains.Values)
            {
                $replicas = @($d.Dcs | Where-Object { $m.ReplicaSkip -notcontains $_.Orig } | ForEach-Object { Get-StubNtds $_ })
                New-Stub @{ nCName="DC=DomainDnsZones,$($d.Dn)"; systemFlags=5; 'msDS-NC-Replica-Locations'=$replicas }
                New-Stub @{ nCName=$d.Dn; systemFlags=3; 'msDS-NC-Replica-Locations'=$null }
            }
            $all = @($m.Dcs | Where-Object { $m.ReplicaSkip -notcontains $_.Orig } | ForEach-Object { Get-StubNtds $_ })
            New-Stub @{ nCName=('DC=ForestDnsZones,{0}' -f (Get-StubDn $m.Forest)); systemFlags=5; 'msDS-NC-Replica-Locations'=$all }
        }
        'CN=Enrollment Services,*'
        {
            foreach ($ca in $m.Issuing)
            {
                New-Stub @{ Name=$ca.Name; cACertificate=@(, $ca.Cert); dNSHostName=$ca.Host; certificateTemplates=$ca.Templates }
            }
        }
        'CN=Certification Authorities,*'
        {
            foreach ($ca in $m.RootCas)
            {
                New-Stub @{ Name=$ca.Name; cACertificate=@($ca.Certs); dNSHostName=$null; certificateTemplates=$null }
            }
        }
        'CN=Certificate Templates,*'
        {
            foreach ($t in $m.Templates)
            {
                New-Stub @{ Name=$t }
            }
        }
        'CN=Microsoft Exchange,*'
        {
            if ($m.Exchange) { New-Stub @{ Name=$m.Exchange.Org; DistinguishedName="CN=$($m.Exchange.Org),$SearchBase" } }
        }
        'CN=NetServices,*'
        {
            New-Stub @{ Name='DhcpRoot' }
            foreach ($name in $m.Dhcp)
            {
                New-Stub @{ Name=$name }
            }
        }
        default
        {
            # Внутри организации Exchange: серверы, DAG и базы
            if (-not $m.Exchange) { return }
            if ($Filter -like '*msExchExchangeServer*')
            {
                foreach ($s in $m.Exchange.Servers)
                {
                    $dag = if ($s.Dag) { "CN=$($s.Dag),CN=Database Availability Groups" } else { $null }
                    $server =
                    @{
                        Name                           = $s.Name
                        serialNumber                   = @($s.Version)
                        msExchServerSite               = "CN=$($s.Site),CN=Sites"
                        msExchMDBAvailabilityGroupLink = $dag
                        msExchCurrentServerRoles       = $s.Roles
                        networkAddress                 = @(('ncacn_ip_tcp:{0}.{1}' -f $s.Name.ToLower(), $m.Forest), 'ncalrpc:x')
                    }
                    New-Stub $server
                }
            }
            elseif ($Filter -like '*MDBAvailabilityGroup*')
            {
                foreach ($dag in $m.Exchange.Dags)
                {
                    New-Stub @{ Name=$dag }
                }
            }
            else
            {
                for ($i = 1; $i -le $m.Exchange.Dbs; $i++)
                {
                    New-Stub @{ Name="DB$i" }
                }
            }
        }
    }
}

# Функция ищет в домене группу по SID или учётки по основной группе (primaryGroupID)
function Get-StubObject
{
    param([string]$Server, [string]$Filter)
    $m = $StubModel
    Assert-StubReachable $Server
    if ($Filter -match '^\(objectSid=(.+)\)$')
    {
        $d = Get-StubDomain $Server
        if ($d.Priv.ContainsKey($Matches[1])) { New-Stub @{ Dn=$d.Priv[$Matches[1]] } }
        return
    }
    $rid = [int]($Filter -replace '\D')
    foreach ($dn in @($m.Objects.Keys))
    {
        $o = $m.Objects[$dn]
        if ($o.Primary -ne $rid -or (Get-StubDomainOf $dn) -ne $Server) { continue }
        # При поиске по домену AD может не вернуть вычисляемый msDS-PrincipalName: имя собирается из sAMAccountName
        New-Stub @{ Dn=$dn; 'msDS-PrincipalName'=$null; sAMAccountName=($o.Principal -replace '^.*\\'); userAccountControl=$o.Uac }
    }
}

#endregion Поиск в модели

#region LDAP

# Функция возвращает DN раздела конфигурации леса, которому принадлежит сервер
function Get-StubCfg
{
    param([string]$Server)
    foreach ($name in $StubModel.Forests.Keys)
    {
        if ($Server -eq $name -or $Server -like "*.$name") { return 'CN=Configuration,{0}' -f (Get-StubDn $name) }
    }
    'CN=Configuration,{0}' -f (Get-StubDn $StubModel.Forest)
}

# Функция переводит SID из строки в двоичный вид, как его отдаёт LDAP
function ConvertTo-StubSidBytes
{
    param([string]$Sid)
    $id = [System.Security.Principal.SecurityIdentifier]::new($Sid)
    $bytes = [byte[]]::new($id.BinaryLength)
    $id.GetBinaryForm($bytes, 0)
    , $bytes
}

# Заглушка Find-DcByDns: в тестах DNS не спрашивается, имя домена остаётся как есть
function Find-DcByDns
{
    param([string]$Domain)
    @()
}

# Заглушки ввода учётных данных: в тестах ввода нет никогда, вызов без своей заглушки в проверке — ошибка
function Get-Credential
{
    param([string]$Message)
    throw 'Get-Credential в тестах: нужна заглушка в проверке'
}

function Read-AdCredential
{
    param([string]$Server)
    throw 'Read-AdCredential в тестах: нужна заглушка в проверке'
}

# Заглушка Test-TcpPort: не отвечают недоступные домены и выключенные DC
function Test-TcpPort
{
    param([string]$Server, [int]$Port)
    $m = $StubModel
    if (@($m.Unreachable | Where-Object { $Server -eq $_ -or $Server -like "*.$_" }).Count) { return $false }
    $dc = @($m.Dcs | Where-Object { $_.Host -eq $Server })
    -not ($dc.Count -and $m.Down -contains $dc[0].Orig)
}

# Заглушка Resolve-Ipv4: адрес DC из модели
function Resolve-Ipv4
{
    param([string]$HostName)
    @($StubModel.Dcs | Where-Object { $_.Host -eq $HostName } | ForEach-Object { $_.IP })
}

# Заглушка Get-LdapRootDse: недоступный домен и выключенный DC не отвечают и по LDAP
function Get-LdapRootDse
{
    param([string]$Server, [hashtable]$Cred)
    Assert-StubReachable $Server
    $dc = @($StubModel.Dcs | Where-Object { $_.Host -eq $Server })
    if ($dc.Count -and $StubModel.Down -contains $dc[0].Orig) { throw "Сервер $Server не отвечает" }
    $cfg = Get-StubCfg $Server
    $rootNc = $cfg -replace '^CN=Configuration,'
    New-Stub @{ Config=$cfg; Schema="CN=Schema,$cfg"; RootNc=$rootNc; DefaultNc=$rootNc; ForestLevel=7 }
}

# Функция отвечает на чтение одного объекта по LDAP: корни доменов, хозяева операций, служебные объекты
function Get-StubLdapBase
{
    param([string]$Base)
    $m = $StubModel
    $ntdsOf =
    {
        param($Domain)
        if ($Domain.Dcs.Count) { Get-StubNtds $Domain.Dcs[0] } else { $null }
    }
    $root = $m.Domains[$m.Forest]
    switch -Wildcard ($Base)
    {
        'CN=ms-Exch-Schema*'
        {
            if (-not $m.Exchange) { throw 'Схема не расширена под Exchange' }
            return New-Stub @{ Dn=$Base; rangeUpper=17003 }
        }
        'CN=Schema,*'            { return New-Stub @{ Dn=$Base; fSMORoleOwner=(& $ntdsOf $root); objectVersion=88 } }
        'CN=Directory Service,*' { return New-Stub @{ Dn=$Base; tombstoneLifetime=180 } }
        'CN=Partitions,*'
        {
            $feature = if ($m.RecycleBin) { @("CN=Recycle Bin Feature,CN=Optional Features,$Base") } else { $null }
            return New-Stub @{ Dn=$Base; fSMORoleOwner=(& $ntdsOf $root); 'msDS-EnabledFeature'=$feature }
        }
    }
    if ($m.Objects.ContainsKey($Base))
    {
        $o = $m.Objects[$Base]
        $sid = if ($o.Sid) { ConvertTo-StubSidBytes $o.Sid } else { $null }
        $member = if ($o.member.Count) { $o.member } else { $null }
        $obj = @{ Dn=$Base; objectClass=@('top', $o.objectClass); 'msDS-PrincipalName'=$o.Principal; member=$member }
        $obj += @{ objectSid=$sid; userAccountControl=$o.Uac }
        return New-Stub $obj
    }
    $d = Get-StubDomain (Get-StubDomainOf $Base)
    switch -Wildcard ($Base)
    {
        'CN=krbtgt,*'      { New-Stub @{ Dn=$Base; pwdLastSet=(Get-Date).AddDays(-200).ToFileTime() } }
        'CN=RID Manager*'  { New-Stub @{ Dn=$Base; fSMORoleOwner=(& $ntdsOf $d) } }
        'CN=Infrastructure,*' { New-Stub @{ Dn=$Base; fSMORoleOwner=(& $ntdsOf $d) } }
        default
        {
            $gpLink = if ($d.Links.ContainsKey($d.Dn)) { $d.Links[$d.Dn] -join '' } else { $null }
            $head = @{ Dn=$Base; 'msDS-Behavior-Version'=7; fSMORoleOwner=(& $ntdsOf $d); gPLink=$gpLink }
            $head += @{ 'ms-DS-MachineAccountQuota'=10; minPwdLength=12; lockoutThreshold=10; objectSid=(ConvertTo-StubSidBytes $d.Sid) }
            New-Stub $head
        }
    }
}

# Заглушка Find-LdapEntry: отвечает из модели по фильтру поиска
function Find-LdapEntry
{
    param([string]$Server, [hashtable]$Cred, [string]$Base, [string]$Filter, [string[]]$Props, [string]$Scope)
    $m = $StubModel
    Assert-StubReachable $Server
    if ($Scope -eq 'Base') { return Get-StubLdapBase $Base }
    $cfg = Get-StubCfg $Server
    switch -Wildcard ($Filter)
    {
        '*systemFlags*'
        {
            $names = @($m.Domains.Keys)
            foreach ($name in $m.Forests.Keys)
            {
                if ($cfg -eq ('CN=Configuration,{0}' -f (Get-StubDn $name))) { $names = @($m.Forests[$name]) }
            }
            foreach ($name in $names)
            {
                $netBios = if ($m.Domains.Contains($name)) { $m.Domains[$name].NetBios } else { ($name -split '\.')[0].ToUpper() }
                New-Stub @{ Dn="CN=$netBios,$Base"; dnsRoot=$name; nETBIOSName=$netBios; nCName=(Get-StubDn $name) }
            }
        }
        '(objectClass=server)'
        {
            foreach ($dc in $m.Dcs)
            {
                New-Stub @{ Dn=((Get-StubNtds $dc) -replace '^CN=NTDS Settings,'); dNSHostName=$dc.Host }
            }
        }
        '(objectClass=nTDSDSA)'
        {
            foreach ($dc in $m.Dcs)
            {
                New-Stub @{ Dn=(Get-StubNtds $dc); options=[int]$dc.GC }
            }
        }
        '*objectCategory=person*'
        {
            foreach ($u in (Get-StubDomain $Server).Users)
            {
                $uac = 0x200
                if (-not $u.Enabled) { $uac += 0x2 }
                if ($u.PasswordNeverExpires) { $uac += 0x10000 }
                $user = @{ Dn=$u.DistinguishedName; sAMAccountName=$u.SamAccountName; userAccountControl=$uac }
                $user += @{ lastLogonTimestamp=$u.LastLogonTimestamp; whenCreated=$u.whenCreated; objectSid=(ConvertTo-StubSidBytes $u.SID) }
                New-Stub $user
            }
        }
        '*objectClass=computer*'
        {
            $d = Get-StubDomain $Server
            foreach ($c in $d.Comps)
            {
                if ($c.objectClass -ne 'computer') { continue }
                $dc = @($d.Dcs | Where-Object { $_.Short -eq $c.Name })
                $uac = 0x1000
                if ($dc.Count) { $uac = if ($dc[0].RODC) { 0x4001000 } else { 0x2000 } }
                if (-not $c.Enabled) { $uac += 0x2 }
                $pc = @{ Dn=$c.DistinguishedName; name=$c.Name; dNSHostName=('{0}.{1}' -f $c.Name.ToLower(), $d.Name) }
                $pc += @{ userAccountControl=$uac; lastLogonTimestamp=$c.LastLogonTimestamp; whenCreated=$c.whenCreated }
                $pc += @{ operatingSystem=$c.OperatingSystem; operatingSystemVersion=$c.OperatingSystemVersion }
                New-Stub $pc
            }
        }
        '(objectClass=group)'
        {
            foreach ($g in (Get-StubDomain $Server).Groups)
            {
                New-Stub @{ Dn=$g }
            }
        }
        '(objectClass=groupPolicyContainer)'
        {
            foreach ($g in (Get-StubDomain $Server).Gpos)
            {
                New-Stub @{ Dn="CN=$($g.Name),$Base"; cn=$g.Name; displayName=$g.displayName; flags=$g.flags; versionNumber=$g.versionNumber; whenChanged=$g.whenChanged }
            }
        }
        '(objectClass=organizationalUnit)'
        {
            foreach ($o in Get-StubOu -Server $Server)
            {
                New-Stub @{ Dn=$o.DistinguishedName; name=$o.Name; gPLink=$o.gPLink; gPOptions=$o.gPOptions }
            }
        }
        '(objectSid=*'       { Get-StubObject $Server $Filter }
        '(primaryGroupID=*'  { Get-StubObject $Server $Filter }
        '(objectClass=crossRef)'
        {
            foreach ($ref in Get-StubSearch $Base $Filter)
            {
                New-Stub @{ Dn="CN=$($ref.nCName),$Base"; nCName=$ref.nCName; systemFlags=$ref.systemFlags; 'msDS-NC-Replica-Locations'=$ref.'msDS-NC-Replica-Locations' }
            }
        }
        { $_ -match 'pKI|certificationAuthority|msExch|dHCPClass' }
        {
            # Сертификаты: один — массив байт, несколько — список массивов, как отдаёт DirectorySearcher
            foreach ($o in Get-StubSearch $Base $Filter)
            {
                $item = @{ Dn=$(if ($o.PSObject.Properties['DistinguishedName']) { $o.DistinguishedName } else { "CN=$($o.Name),$Base" }) }
                foreach ($prop in $o.PSObject.Properties)
                {
                    $item[$prop.Name] = $prop.Value
                }
                if ($item['cACertificate'] -and @($item.cACertificate).Count -eq 1) { $item.cACertificate = [byte[]]@($item.cACertificate)[0] }
                New-Stub $item
            }
        }
        '*mSSMSManagementPoint*'
        {
            foreach ($mp in Get-StubSearch $Base '')
            {
                New-Stub @{ Dn="CN=SMS-MP,$Base"; mSSMSMPName=$mp.mSSMSMPName; mSSMSSiteCode=$mp.mSSMSSiteCode; mSSMSVersion=$mp.mSSMSVersion }
            }
        }
        '(objectClass=trustedDomain)'
        {
            $dirs = @{ Inbound=1; Outbound=2; BiDirectional=3 }
            foreach ($t in Get-StubTrust -Server $Server)
            {
                $trust = @{ Dn="CN=$($t.Target),$Base"; trustPartner=$t.Target; trustDirection=$dirs[$t.Direction]; trustType=2 }
                $trust.trustAttributes = $t.TrustAttributes + $(if ($t.SelectiveAuthentication) { 0x10 } else { 0 })
                New-Stub $trust
            }
        }
        '(objectClass=subnet)'
        {
            foreach ($net in Get-StubSubnet)
            {
                New-Stub @{ Dn="CN=$($net.Name),$Base"; name=$net.Name; siteObject=$net.Site }
            }
        }
        '(objectClass=site)'
        {
            foreach ($s in $m.Sites)
            {
                New-Stub @{ Dn="CN=$($s.Name),$Base"; name=$s.Name; gPLink=$s.GpLink }
            }
        }
        '(objectClass=siteLink)'
        {
            foreach ($l in Get-StubSiteLink)
            {
                New-Stub @{ Dn="CN=$($l.Name),$Base"; name=$l.Name; cost=$l.Cost; replInterval=$l.ReplicationFrequencyInMinutes; siteList=$l.SitesIncluded }
            }
        }
        '(objectClass=nTDSConnection)'
        {
            foreach ($c in $m.Conns)
            {
                New-Stub @{ Dn=('CN={0},{1}' -f (New-StubGuid), (Get-StubNtds $c[1])); fromServer=(Get-StubNtds $c[0]) }
            }
        }
        default { throw "Заглушка LDAP не знает фильтр $Filter" }
    }
}

#endregion LDAP
