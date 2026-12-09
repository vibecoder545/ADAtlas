<#
    .SYNOPSIS
        Заглушки командлетов модуля ActiveDirectory для тестов
    .DESCRIPTION
        Подменяют командлеты одноимёнными функциями: функции в PowerShell важнее командлетов.
        Лес corp.local из трёх доменов, bad.corp.local недоступен; доверенный лес partner.com из двух доменов.
        Размер леса задаёт $StubSize: тесты собирают снимок настоящим Get-AdSnapshot, а не вручную,
        поэтому новые поля отчёта в тестах дописывать не нужно.
        В группе Admins — вложенная группа из eu.corp.local, циклическая вложенность, участник другого леса,
        встроенный субъект и нечитаемый объект.
    .NOTES
    ===========================================================================
        Название:       AdStub.ps1
        Автор:          Vibe Coder
        Организация:
        Изменен:        09.12.2026
        Версия:         1.0.0
    ===========================================================================
#>

#region Конфигурация

# Сколько объектов добавить к постоянным: в доменах, пользователях, компьютерах, OU и сайтах
$StubSize = @{ Domains=0; Users=0; Comps=0; Ous=0; Sites=0 }

#endregion Конфигурация

#region Функции

# Функция создаёт объект с заданными свойствами
function New-Stub
{
    param([hashtable]$Property)
    [pscustomobject]$Property
}

# Функция возвращает строки по шаблону с номерами от 1 до Count; при Count = 0 — ничего
function Get-StubRange
{
    param([int]$Count, [string]$Format)
    for ($i = 1; $i -le $Count; $i++)
    {
        $Format -f $i
    }
}

# Функция возвращает DN домена по его DNS-имени
function Get-StubDn
{
    param([string]$Name)
    'DC=' + ($Name -replace '\.', ',DC=')
}

#endregion Функции

#region Лес и домены

# Заглушка Get-ADForest: partner.com — доверенный лес, остальное — corp.local
function Get-ADForest
{
    param($Server, $Credential)
    if ($Server -like '*partner*')
    {
        return New-Stub @{ Name='partner.com'; RootDomain='partner.com'; Domains=@('partner.com', 'kz.partner.com') }
    }
    $forest =
    @{
        Name               = 'corp.local'
        ForestMode         = 'Windows2016Forest'
        RootDomain         = 'corp.local'
        SchemaMaster       = 'dc1.corp.local'
        DomainNamingMaster = 'dc1.corp.local'
        Domains            = @('corp.local', 'eu.corp.local', 'bad.corp.local') + @(Get-StubRange $StubSize.Domains 'd{0}.corp.local')
    }
    New-Stub $forest
}

# Заглушка Get-ADRootDSE
function Get-ADRootDSE
{
    param($Server, $Credential)
    $rootDse =
    @{
        configurationNamingContext = 'CN=Configuration,DC=corp,DC=local'
        schemaNamingContext        = 'CN=Schema,CN=Configuration,DC=corp,DC=local'
    }
    New-Stub $rootDse
}

# Заглушка Get-ADOptionalFeature: корзина AD включена
function Get-ADOptionalFeature
{
    param($Server, $Credential, $Filter)
    New-Stub @{ EnabledScopes=@('x') }
}

# Заглушка Get-ADDomain: bad.corp.local недоступен
function Get-ADDomain
{
    param($Server, $Credential)
    if ($Server -eq 'bad.corp.local') { throw 'ADWS недоступен' }
    $parent = if ($Server -eq 'corp.local') { $null } else { 'corp.local' }
    $domain =
    @{
        DNSRoot              = $Server
        NetBIOSName          = ($Server -split '\.')[0].ToUpper()
        DistinguishedName    = Get-StubDn $Server
        DomainMode           = 'Windows2016Domain'
        ParentDomain         = $parent
        PDCEmulator          = "dc1.$Server"
        RIDMaster            = "dc1.$Server"
        InfrastructureMaster = "dc1.$Server"
        DomainSID            = 'S-1-5-21-1-2-3'
    }
    New-Stub $domain
}

# Заглушка Get-ADDefaultDomainPasswordPolicy
function Get-ADDefaultDomainPasswordPolicy
{
    param($Server, $Credential)
    New-Stub @{ MinPasswordLength=7; LockoutThreshold=0 }
}

# Заглушка Get-ADTrust: лесное доверие с partner.com
function Get-ADTrust
{
    param($Server, $Credential, $Filter)
    $trust =
    @{
        Target                  = 'partner.com'
        Direction               = 'Outbound'
        TrustType               = 'Uplevel'
        ForestTransitive        = $true
        IntraForest             = $false
        SelectiveAuthentication = $true
        SIDFilteringQuarantined = $false
    }
    New-Stub $trust
}

#endregion Лес и домены

#region Объекты

# Заглушка Get-ADUser: давно не входивший, в CN=Users, отключённый
function Get-ADUser
{
    param($Server, $Credential, $Identity, $Filter, $LDAPFilter, $Properties)
    if ($Identity) { return New-Stub @{ PasswordLastSet=(Get-Date).AddDays(-400) } }
    $dn = Get-StubDn $Server
    $lastLogon = (Get-Date).AddDays(-200).ToFileTime()
    New-Stub @{ DistinguishedName="CN=u1,OU=Staff,$dn"; SamAccountName='u1'; SID='S-1-5-21-1-2-3-1105'; Enabled=$true; LastLogonTimestamp=0; whenCreated=(Get-Date).AddYears(-1); PasswordNeverExpires=$true }
    New-Stub @{ DistinguishedName="CN=u2,CN=Users,$dn"; SamAccountName='u2'; SID='S-1-5-21-1-2-3-1106'; Enabled=$true; LastLogonTimestamp=$lastLogon; whenCreated=(Get-Date).AddYears(-2); PasswordNeverExpires=$false }
    New-Stub @{ DistinguishedName="CN=u3,CN=Users,$dn"; SamAccountName='u3'; SID='S-1-5-21-1-2-3-501'; Enabled=$false; LastLogonTimestamp=$null; whenCreated=(Get-Date); PasswordNeverExpires=$false }
    $i = 0
    foreach ($name in (Get-StubRange $StubSize.Users 'user{0}'))
    {
        $i++
        New-Stub @{ DistinguishedName="CN=$name,OU=Staff,$dn"; SamAccountName=$name; SID="S-1-5-21-1-2-3-$(2000 + $i)"; Enabled=$true; LastLogonTimestamp=0; whenCreated=(Get-Date).AddYears(-1); PasswordNeverExpires=$false }
    }
}

# Заглушка Get-ADComputer: компьютер в CN=Computers и компьютер без ОС
function Get-ADComputer
{
    param($Server, $Credential, $Filter, $Properties)
    $dn = Get-StubDn $Server
    New-Stub @{ DistinguishedName="CN=pc1,CN=Computers,$dn"; Name='PC1'; Enabled=$true; LastLogonTimestamp=0; whenCreated=(Get-Date).AddYears(-1); OperatingSystem='Windows 10 Pro' }
    New-Stub @{ DistinguishedName="CN=lx,OU=Staff,$dn"; Name='LX'; Enabled=$true; LastLogonTimestamp=0; whenCreated=(Get-Date); OperatingSystem=$null }
    $osList = 'Windows 11 Enterprise', 'Windows Server 2022 Standard', 'Windows 7 Professional', 'REDOS'
    $i = 0
    foreach ($name in (Get-StubRange $StubSize.Comps 'PC{0}'))
    {
        $i++
        New-Stub @{ DistinguishedName="CN=$name,OU=Staff,$dn"; Name=$name; Enabled=$true; LastLogonTimestamp=(Get-Date).ToFileTime(); whenCreated=(Get-Date); OperatingSystem=$osList[$i % 4] }
    }
}

# Заглушка Get-ADGroup: любая привилегированная группа указывает на Admins
function Get-ADGroup
{
    param($Server, $Credential, $Filter, $Identity)
    if ($Identity) { return New-Stub @{ DistinguishedName='CN=Admins,CN=Builtin,DC=corp,DC=local' } }
    New-Stub @{ DistinguishedName='CN=g1,OU=Staff,DC=corp,DC=local' }
}

# Заглушка Get-ADOrganizationalUnit: OU с блокировкой наследования и пустая OU
function Get-ADOrganizationalUnit
{
    param($Server, $Credential, $Filter, $Properties)
    $dn = Get-StubDn $Server
    New-Stub @{ DistinguishedName="OU=Staff,$dn"; Name='Staff'; gPLink='[LDAP://cn={AAAA-1},cn=policies,cn=system,DC=x;0]'; gPOptions=1 }
    New-Stub @{ DistinguishedName="OU=Empty,$dn"; Name='Empty'; gPLink=$null; gPOptions=$null }
    foreach ($name in (Get-StubRange $StubSize.Ous 'Dept{0}'))
    {
        New-Stub @{ DistinguishedName="OU=$name,OU=Staff,$dn"; Name=$name; gPLink=$null; gPOptions=$null }
    }
}

# Заглушка Get-ADDomainController: DC на устаревшей ОС
function Get-ADDomainController
{
    param($Server, $Credential, $Filter, [switch]$Discover, $Service)
    New-Stub @{ HostName="dc1.$Server"; Name='DC1'; Site='HQ'; OperatingSystem='Windows Server 2012 R2 Standard'; IPv4Address='10.0.0.5'; IsGlobalCatalog=$true; IsReadOnly=$false }
}

#endregion Объекты

#region Репликация

# Заглушка Get-ADReplicationSubnet: подсеть сайта и подсеть без сайта
function Get-ADReplicationSubnet
{
    param($Server, $Credential, $Filter)
    New-Stub @{ Name='10.0.0.0/24'; Site='CN=HQ,CN=Sites,CN=Configuration,DC=corp,DC=local' }
    New-Stub @{ Name='10.9.0.0/24'; Site=$null }
    $i = 0
    foreach ($name in (Get-StubRange $StubSize.Sites 'BR{0}'))
    {
        $i++
        New-Stub @{ Name="10.1.$i.0/24"; Site="CN=$name,CN=Sites,CN=Configuration,DC=corp,DC=local" }
    }
}

# Заглушка Get-ADReplicationSiteLink
function Get-ADReplicationSiteLink
{
    param($Server, $Credential, $Filter, $Properties)
    New-Stub @{ Name='HQ-BR'; Cost=100; ReplicationFrequencyInMinutes=180; SitesIncluded=@('CN=HQ,CN=Sites,DC=x', 'CN=BR,CN=Sites,DC=x') }
}

# Заглушка Get-ADReplicationConnection
function Get-ADReplicationConnection
{
    param($Server, $Credential, $Filter)
    $from = 'CN=NTDS Settings,CN=DC1,CN=Servers,CN=HQ,DC=x'
    New-Stub @{ ReplicateFromDirectoryServer=$from; ReplicateToDirectoryServer='CN=DC2,CN=Servers,CN=HQ,DC=x' }
}

# Заглушка Get-ADReplicationFailure: DC в eu.corp.local недоступен
function Get-ADReplicationFailure
{
    param($Target, $Credential)
    if ($Target -like 'dc1.eu*') { throw 'RPC unavailable' }
    New-Stub @{ FailureCount=3 }
}

#endregion Репликация

#region Get-ADObject

# Заглушка Get-ADObject: участники групп, конфигурация, PKI, Exchange, DHCP
function Get-ADObject
{
    param($Server, $Credential, $Identity, $Filter, $Properties, $SearchBase, $SearchScope, $LDAPFilter)
    if ($LDAPFilter) { return New-Stub @{ Name='m' } }

    # Admins: вложенная группа, участник другого леса, встроенный субъект, объект недоступного домена
    if ($Properties -contains 'member')
    {
        $fsp = 'CN=ForeignSecurityPrincipals,DC=corp,DC=local'
        $members = @()
        if ($Identity -like 'CN=Admins,*')
        {
            $members =
                'CN=admin,CN=Users,DC=corp,DC=local', 'CN=Nested,OU=G,DC=eu,DC=corp,DC=local',
                "CN=S-1-5-21-9-9-9-1105,$fsp", "CN=S-1-5-11,$fsp", 'CN=ghost,CN=Users,DC=bad,DC=corp,DC=local'
        }
        if ($Identity -like 'CN=Nested,*')
        {
            # Обратная ссылка на Admins — циклическая вложенность
            $members =
                'CN=eu admin,OU=A,DC=eu,DC=corp,DC=local', 'CN=admin,CN=Users,DC=corp,DC=local',
                'CN=Admins,CN=Builtin,DC=corp,DC=local'
        }
        return New-Stub @{ member=$members }
    }
    if ($Properties -contains 'msDS-PrincipalName')
    {
        if ($Server -eq 'bad.corp.local') { throw 'нет доступа' }
        $class = if ($Identity -like 'CN=Nested,*') { 'group' } else { 'user' }
        $netBios = (($Identity -split ',DC=')[1]).ToUpper()
        $principal = '{0}\{1}' -f $netBios, (($Identity -split ',')[0] -replace 'CN=')
        return New-Stub @{ objectClass=$class; 'msDS-PrincipalName'=$principal }
    }

    if ($Identity -like 'CN=Schema*') { return New-Stub @{ objectVersion=88 } }
    if ($Identity -like 'CN=Directory Service*') { return New-Stub @{ tombstoneLifetime=180 } }
    if ($Identity -like 'CN=ms-Exch*') { return New-Stub @{ rangeUpper=17003 } }
    if ($Identity) { return New-Stub @{ gPLink='[LDAP://cn={BBBB-2},cn=policies;0]'; 'ms-DS-MachineAccountQuota'=10 } }

    switch -Wildcard ($SearchBase)
    {
        'CN=Sites,*'
        {
            New-Stub @{ Name='HQ'; gPLink=$null }
            New-Stub @{ Name='BR'; gPLink=$null }
            foreach ($name in (Get-StubRange $StubSize.Sites 'BR{0}'))
            {
                New-Stub @{ Name=$name; gPLink=$null }
            }
        }
        'CN=Policies,*'
        {
            New-Stub @{ Name='{AAAA-1}'; displayName='Linked'; flags=0; versionNumber=5; whenChanged=(Get-Date) }
            New-Stub @{ Name='{CCCC-3}'; displayName='Orphan'; flags=3; versionNumber=0; whenChanged=$null }
        }
        'CN=System Management,*' { throw 'no container' }
        'CN=Partitions,*'
        {
            $replicas = @('CN=NTDS Settings,CN=DC1,CN=Servers,DC=x')
            New-Stub @{ nCName='DC=DomainDnsZones,DC=corp,DC=local'; systemFlags=5; 'msDS-NC-Replica-Locations'=$replicas }
            New-Stub @{ nCName='DC=corp,DC=local'; systemFlags=3; 'msDS-NC-Replica-Locations'=$null }
        }
        'CN=Enrollment Services,*' { New-Stub @{ Name='SUB'; cACertificate=@(); dNSHostName='pki'; certificateTemplates=@('a') } }
        'CN=Certification Authorities,*' { New-Stub @{ Name='ROOT'; cACertificate=$null; dNSHostName=$null; certificateTemplates=$null } }
        'CN=Certificate Templates,*' { New-Stub @{ Name='t1' } }
        'CN=Microsoft Exchange,*' { New-Stub @{ Name='ORG'; DistinguishedName='CN=ORG,CN=Microsoft Exchange,DC=x' } }
        'CN=ORG,*'
        {
            if ($Filter -like '*msExchExchangeServer*')
            {
                $server =
                @{
                    Name                           = 'EX1'
                    serialNumber                   = @('Version 15.2 (Build 31748.4)')
                    msExchServerSite               = 'CN=HQ,DC=x'
                    msExchMDBAvailabilityGroupLink = $null
                    msExchCurrentServerRoles       = 38
                    networkAddress                 = @('ncacn_ip_tcp:ex1.corp.local', 'x')
                }
                New-Stub $server
            }
            elseif ($Filter -notlike '*MDBAvailabilityGroup*')
            {
                New-Stub @{ Name='db1' }
            }
        }
        'CN=NetServices,*'
        {
            New-Stub @{ Name='DhcpRoot' }
            New-Stub @{ Name='dhcp1.corp.local' }
        }
    }
}

#endregion Get-ADObject
