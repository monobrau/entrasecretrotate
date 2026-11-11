#Requires -Version 7.0
<#
.SYNOPSIS
    Web UI for Entra ID secret rotation and Barracuda XDR ATR permissions.

.DESCRIPTION
    Serves a browser UI (default http://127.0.0.1:8785/) that uses the same Graph app
    registrations as Exchange Online Analyzer (EOA / XOA) via GraphAppCredential.psm1.
    App create/update/delete stays in XOA. This runner only consumes EOA-prefixed creds.

.EXAMPLE
    .\Start-WebRunner.ps1
    .\Start-WebRunner.ps1 -NoBrowser -ListenLab
#>
param(
    [int]$Port = 8785,
    [switch]$NoBrowser,
    [switch]$ListenLab
)

$ErrorActionPreference = 'Stop'
# systemd does not set TEMP. Graph app sign-in writes its device-code files there.
if ([string]::IsNullOrWhiteSpace([string]$env:TEMP)) {
    $fallbackTemp = if (-not [string]::IsNullOrWhiteSpace([string]$env:TMPDIR)) { [string]$env:TMPDIR } elseif (-not [string]::IsNullOrWhiteSpace([string]$env:TMP)) { [string]$env:TMP } else { '/tmp' }
    if (-not (Test-Path -LiteralPath $fallbackTemp)) {
        New-Item -ItemType Directory -Path $fallbackTemp -Force | Out-Null
    }
    $env:TEMP = $fallbackTemp
}
if ([string]::IsNullOrWhiteSpace([string]$env:TMP)) { $env:TMP = [string]$env:TEMP }
if ([string]::IsNullOrWhiteSpace([string]$env:LOCALAPPDATA)) {
    $localApp = if (-not [string]::IsNullOrWhiteSpace([string]$env:HOME)) { Join-Path ([string]$env:HOME) '.local/share' } else { '/var/lib/entrasecretrotate' }
    if (-not (Test-Path -LiteralPath $localApp)) {
        New-Item -ItemType Directory -Path $localApp -Force | Out-Null
    }
    $env:LOCALAPPDATA = $localApp
}
$script:RunnerRoot = $PSScriptRoot
$script:ProjectRoot = Split-Path $PSScriptRoot -Parent
. (Join-Path $script:RunnerRoot 'LabUsers.ps1')
$script:ListenPort = $Port
$script:ListenLab = [bool]$ListenLab
$script:PublicUrl = "http://127.0.0.1:$Port/"
if (-not [string]::IsNullOrWhiteSpace([string]$env:ESR_PUBLIC_URL)) {
    $script:PublicUrl = [string]$env:ESR_PUBLIC_URL
    if (-not $script:PublicUrl.EndsWith('/')) { $script:PublicUrl += '/' }
}
$script:Sessions = [hashtable]::Synchronized(@{})
$script:SessionCreateGate = [object]::new()
$script:ShutdownRequested = $false
$script:AddRevokeSessions = $true
if ($env:ESR_ADD_REVOKE_SESSIONS -eq '0') { $script:AddRevokeSessions = $false }
$script:SecretDisplayNameTemplate = if ($env:ESR_SECRET_NAME_TEMPLATE) { [string]$env:ESR_SECRET_NAME_TEMPLATE } else { 'secret{YEAR}' }

# Prefer shared XOA GraphAppCredential module (Linux store + WCM)
$xoaRoot = [string]$env:ESR_XOA_ROOT
if ([string]::IsNullOrWhiteSpace($xoaRoot)) {
    $candidate = Join-Path (Split-Path $script:ProjectRoot -Parent) 'exchangeonlineanalyzer'
    if (Test-Path (Join-Path $candidate 'Modules\GraphAppCredential.psm1')) {
        $xoaRoot = $candidate
    } elseif (Test-Path '/opt/exchangeonlineanalyzer/Modules/GraphAppCredential.psm1') {
        $xoaRoot = '/opt/exchangeonlineanalyzer'
    }
}
$graphCredModule = $null
if ($xoaRoot) {
    $p = Join-Path $xoaRoot 'Modules\GraphAppCredential.psm1'
    if (Test-Path -LiteralPath $p) { $graphCredModule = $p }
}
if (-not $graphCredModule) {
    $local = Join-Path $script:ProjectRoot 'Modules\GraphAppCredential.psm1'
    if (Test-Path -LiteralPath $local) { $graphCredModule = $local }
}
if (-not $graphCredModule) {
    throw 'GraphAppCredential.psm1 not found. Set ESR_XOA_ROOT to the ExchangeOnlineAnalyzer install path.'
}
Import-Module $graphCredModule -Force

# Default Linux lab store (same file XOA uses when HOME-based path is empty)
if ([string]::IsNullOrWhiteSpace([string]$env:EOA_CREDENTIAL_STORE) -and -not [System.Runtime.InteropServices.RuntimeInformation]::IsOSPlatform([System.Runtime.InteropServices.OSPlatform]::Windows)) {
    $labStore = '/var/lib/exchangeonlineanalyzer/.exchangeonlineanalyzer/graph-apps.json'
    if (Test-Path -LiteralPath $labStore) {
        $env:EOA_CREDENTIAL_STORE = $labStore
    }
}

function Write-JsonResponse {
    param(
        [System.Net.HttpListenerResponse]$Response,
        $Body,
        [int]$StatusCode = 200
    )
    try {
        if (-not $Response.OutputStream.CanWrite) { return }
        $json = $Body | ConvertTo-Json -Depth 10 -Compress
        $bytes = [Text.Encoding]::UTF8.GetBytes($json)
        $Response.StatusCode = $StatusCode
        $Response.ContentType = 'application/json; charset=utf-8'
        $Response.ContentLength64 = $bytes.Length
        $Response.OutputStream.Write($bytes, 0, $bytes.Length)
    } finally {
        try { $Response.OutputStream.Close() } catch { }
        try { $Response.Close() } catch { }
    }
}

function Write-BytesResponse {
    param(
        [System.Net.HttpListenerResponse]$Response,
        [byte[]]$Bytes,
        [string]$ContentType,
        [int]$StatusCode = 200
    )
    try {
        if (-not $Response.OutputStream.CanWrite) { return }
        $Response.StatusCode = $StatusCode
        $Response.ContentType = $ContentType
        $Response.ContentLength64 = $Bytes.Length
        $Response.OutputStream.Write($Bytes, 0, $Bytes.Length)
    } finally {
        try { $Response.OutputStream.Close() } catch { }
        try { $Response.Close() } catch { }
    }
}

function Get-RequestBodyObject {
    param([System.Net.HttpListenerRequest]$Request)
    if (-not $Request.HasEntityBody) { return $null }
    $reader = New-Object System.IO.StreamReader($Request.InputStream, $Request.ContentEncoding)
    try {
        $raw = $reader.ReadToEnd()
        if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
        return $raw | ConvertFrom-Json
    } finally {
        $reader.Dispose()
    }
}

function Get-SessionId {
    param([System.Net.HttpListenerRequest]$Request)
    $cookie = $Request.Cookies['esr_sid']
    if ($cookie -and $cookie.Value) { return [string]$cookie.Value }
    return $null
}

function Get-OrCreateSession {
    param(
        [System.Net.HttpListenerRequest]$Request,
        [System.Net.HttpListenerResponse]$Response
    )
    $sid = Get-SessionId -Request $Request
    [System.Threading.Monitor]::Enter($script:SessionCreateGate)
    try {
        if ($sid -and $script:Sessions.ContainsKey($sid)) {
            return $script:Sessions[$sid]
        }
        $sid = [guid]::NewGuid().ToString('N')
        $session = [ordered]@{
            Id        = $sid
            TenantId  = $null
            Token     = $null
            TokenExp  = [datetime]::MinValue
            OrgName   = $null
            Gate      = [object]::new()
        }
        $script:Sessions[$sid] = $session
    } finally {
        [System.Threading.Monitor]::Exit($script:SessionCreateGate)
    }
    $c = New-Object System.Net.Cookie('esr_sid', $sid, '/')
    $c.HttpOnly = $true
    $Response.SetCookie($c)
    return $session
}

function Invoke-GraphGet {
    param(
        [string]$Token,
        [string]$Uri
    )
    $headers = @{ Authorization = "Bearer $Token" }
    return Invoke-RestMethod -Method Get -Uri $Uri -Headers $headers -ErrorAction Stop
}

function Invoke-GraphJson {
    param(
        [string]$Token,
        [string]$Method,
        [string]$Uri,
        $Body = $null
    )
    $headers = @{
        Authorization = "Bearer $Token"
        'Content-Type' = 'application/json'
    }
    $params = @{
        Method      = $Method
        Uri         = $Uri
        Headers     = $headers
        ErrorAction = 'Stop'
    }
    if ($null -ne $Body) {
        $params.Body = ($Body | ConvertTo-Json -Depth 12 -Compress)
    }
    return Invoke-RestMethod @params
}

function Get-GraphPaged {
    param(
        [string]$Token,
        [string]$Uri
    )
    $items = [System.Collections.Generic.List[object]]::new()
    $next = $Uri
    while ($next) {
        $page = Invoke-GraphGet -Token $Token -Uri $next
        if ($page.value) {
            foreach ($v in @($page.value)) { $items.Add($v) }
        }
        $next = $page.'@odata.nextLink'
    }
    return $items
}

function Ensure-SessionToken {
    param($Session)
    if (-not $Session.TenantId) { throw 'Not connected. Select a tenant first.' }
    if ($Session.Token -and $Session.TokenExp -gt (Get-Date).AddMinutes(2)) {
        return $Session.Token
    }
    $token = Get-GraphAppTokenFromWCM -TenantId $Session.TenantId -Prefix EOA
    if (-not $token) { throw "Failed to get Graph token for tenant $($Session.TenantId). Check XOA app registration / admin consent." }
    $Session.Token = $token
    $Session.TokenExp = (Get-Date).AddMinutes(50)
    return $token
}

function Get-SecretDisplayName {
    $year = (Get-Date).Year
    return ($script:SecretDisplayNameTemplate -replace '\{YEAR\}', "$year")
}

function Get-BarracudaAtrPermissions {
    $list = @(
        @{ Id = '741f803b-c850-494e-b5df-cde7c675a1ca'; Name = 'User.ReadWrite.All' }
        @{ Id = '3011c876-62b7-4ada-afa2-506cbbecc68c'; Name = 'User.EnableDisableAccount.All' }
    )
    if ($script:AddRevokeSessions) {
        $list += @{ Id = '77f3a031-c388-4f99-b373-dc68676a979e'; Name = 'User.RevokeSessions.All' }
    }
    return $list
}

$script:XdrTokenCache = [hashtable]::Synchronized(@{})
$script:XdrGate = [object]::new()

function Get-XdrListPath {
    if (-not [string]::IsNullOrWhiteSpace([string]$env:ESR_XDR_LIST_PATH)) {
        return [string]$env:ESR_XDR_LIST_PATH
    }
    return (Join-Path $script:RunnerRoot 'data\xdr-rotation.json')
}

function Get-XdrField {
    param($Row, [string]$Name, $Default = $null)
    if ($null -eq $Row) { return $Default }
    if ($Row -is [System.Collections.IDictionary]) {
        if ($Row.Contains($Name) -and $null -ne $Row[$Name]) { return $Row[$Name] }
        return $Default
    }
    $p = $Row.PSObject.Properties[$Name]
    if (-not $p -or $null -eq $p.Value) { return $Default }
    return $p.Value
}

function ConvertTo-XdrRecord {
    param($Row)
    $name = [string](Get-XdrField $Row 'name' '')
    [ordered]@{
        id                  = [string](Get-XdrField $Row 'id' ([guid]::NewGuid().ToString('N')))
        name                = $name.Trim()
        code                = [string](Get-XdrField $Row 'code' '')
        tenantId            = [string](Get-XdrField $Row 'tenantId' '')
        tenantName          = [string](Get-XdrField $Row 'tenantName' '')
        tenantLocked        = [bool](Get-XdrField $Row 'tenantLocked' $false)
        tenantMatch         = [string](Get-XdrField $Row 'tenantMatch' 'none')
        matchDetail         = [string](Get-XdrField $Row 'matchDetail' '')
        applicationId       = [string](Get-XdrField $Row 'applicationId' '')
        appId               = [string](Get-XdrField $Row 'appId' '')
        appDisplayName      = [string](Get-XdrField $Row 'appDisplayName' '')
        appLocked           = [bool](Get-XdrField $Row 'appLocked' $false)
        appMatch            = [string](Get-XdrField $Row 'appMatch' 'none')
        secretCount         = [int](Get-XdrField $Row 'secretCount' 0)
        activeSecretCount   = [int](Get-XdrField $Row 'activeSecretCount' 0)
        latestSecretEnd     = [string](Get-XdrField $Row 'latestSecretEnd' '')
        latestSecretName    = [string](Get-XdrField $Row 'latestSecretName' '')
        status              = [string](Get-XdrField $Row 'status' 'pending')
        lastError           = [string](Get-XdrField $Row 'lastError' '')
        generatedAt         = [string](Get-XdrField $Row 'generatedAt' '')
        generatedSecretName = [string](Get-XdrField $Row 'generatedSecretName' '')
        updatedAt           = [string](Get-XdrField $Row 'updatedAt' '')
    }
}

function Get-XdrClients {
    Initialize-XdrSeed
    $path = Get-XdrListPath
    if (-not (Test-Path -LiteralPath $path)) { return @() }
    $raw = [System.IO.File]::ReadAllText($path)
    if ([string]::IsNullOrWhiteSpace($raw)) { return @() }
    $doc = $raw | ConvertFrom-Json
    $rows = @()
    if ($doc.clients) { $rows = @($doc.clients) }
    $out = foreach ($row in $rows) {
        if ($null -eq $row) { continue }
        ConvertTo-XdrRecord $row
    }
    return @($out)
}

function Save-XdrClients {
    param([object[]]$Clients)
    $path = Get-XdrListPath
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $parts = foreach ($c in @($Clients)) {
        if ($null -eq $c) { continue }
        ConvertTo-Json -InputObject $c -Depth 5 -Compress
    }
    $body = if (@($parts).Count -eq 0) { '[]' } else { '[' + (@($parts) -join ',') + ']' }
    $json = "{`r`n  `"clients`": $body`r`n}`r`n"
    [System.IO.File]::WriteAllText($path, $json, [Text.UTF8Encoding]::new($false))
}

function Get-XdrMatchKey {
    param([string]$Name)
    if ([string]::IsNullOrWhiteSpace($Name)) { return '' }
    $s = $Name.ToLowerInvariant()
    $s = [regex]::Replace($s, '&', ' and ')
    $s = [regex]::Replace($s, '[^a-z0-9]+', ' ')
    $stop = @('inc', 'llc', 'ltd', 'co', 'company', 'the', 'corp', 'corporation', 'incorporated', 'limited', 'plc', 'pc', 'pllc', 'lp', 'llp')
    $parts = @($s.Split(' ', [System.StringSplitOptions]::RemoveEmptyEntries) | Where-Object { $stop -notcontains $_ })
    return (($parts -join ' ').Trim())
}

function Test-XdrWordMatch {
    param([string]$Haystack, [string]$Needle)
    if ([string]::IsNullOrWhiteSpace($Needle) -or $Needle.Length -lt 4) { return $false }
    if ($Haystack -eq $Needle) { return $true }
    if ($Haystack.StartsWith($Needle + ' ')) { return $true }
    if ($Haystack.EndsWith(' ' + $Needle)) { return $true }
    if ($Haystack.Contains(' ' + $Needle + ' ')) { return $true }
    return $false
}

function Get-XdrTenants {
    $list = @(Get-WCMTenantListWithNames -Prefix EOA -SkipGraphLookup -ErrorAction Stop)
    $rows = foreach ($t in $list) {
        [pscustomobject]@{
            tenantId    = [string]$t.TenantId
            displayName = [string]$t.DisplayName
            displayText = [string]$t.DisplayText
        }
    }
    return @($rows)
}

function Get-XdrCompactKey {
    param([string]$Name)
    $k = (Get-XdrMatchKey $Name) -replace ' ', ''
    foreach ($suf in @('incorporated', 'corporation', 'company', 'inc', 'llc', 'ltd', 'corp')) {
        if ($k.EndsWith($suf) -and $k.Length -gt ($suf.Length + 4)) {
            return $k.Substring(0, $k.Length - $suf.Length)
        }
    }
    return $k
}

function Get-XdrKeyScore {
    param([string]$LeftName, [string]$TenantLabel)
    $key = Get-XdrMatchKey $LeftName
    $tk = Get-XdrMatchKey $TenantLabel
    if (-not $key -or -not $tk) { return $null }
    if ($tk -eq $key) { return [pscustomobject]@{ Score = 100; Note = 'exact' } }
    $ck = Get-XdrCompactKey $LeftName
    $tck = Get-XdrCompactKey $TenantLabel
    if ($ck.Length -ge 6 -and $ck -eq $tck) { return [pscustomobject]@{ Score = 90; Note = 'compact' } }
    if (Test-XdrWordMatch -Haystack $tk -Needle $key) { return [pscustomobject]@{ Score = 80; Note = 'prefix' } }
    if (Test-XdrWordMatch -Haystack $key -Needle $tk) { return [pscustomobject]@{ Score = 70; Note = 'contains' } }
    return $null
}

function Find-XdrTenantMatch {
    param(
        [string]$Name,
        [string]$Code = '',
        [object[]]$Tenants
    )
    $empty = [pscustomobject]@{ Ambiguous = $false; TenantId = ''; TenantName = ''; Note = 'none'; Detail = '' }
    if (-not (Get-XdrMatchKey $Name) -and -not (Get-XdrMatchKey $Code)) { return $empty }
    $scored = foreach ($t in @($Tenants)) {
        if ($null -eq $t) { continue }
        $label = [string]$t.displayName
        if ([string]::IsNullOrWhiteSpace($label)) { $label = [string]$t.DisplayName }
        if ([string]::IsNullOrWhiteSpace($label)) { continue }
        $best = $null
        foreach ($candidate in @($Name, $Code)) {
            $hit = Get-XdrKeyScore -LeftName $candidate -TenantLabel $label
            if ($hit -and (-not $best -or $hit.Score -gt $best.Score)) { $best = $hit }
        }
        if (-not $best) { continue }
        $tid = [string]$t.tenantId
        if ([string]::IsNullOrWhiteSpace($tid)) { $tid = [string]$t.TenantId }
        [pscustomobject]@{
            TenantId = $tid
            TenantName = $label
            Score = $best.Score
            Note = $best.Note
        }
    }
    $scored = @($scored | Where-Object { $null -ne $_ })
    if ($scored.Count -eq 0) { return $empty }
    $top = ($scored | Sort-Object Score -Descending | Select-Object -First 1).Score
    $tied = @($scored | Where-Object { $_.Score -eq $top })
    if ($tied.Count -gt 1) {
        $names = @($tied | ForEach-Object { $_.TenantName } | Select-Object -First 6) -join '; '
        return [pscustomobject]@{ Ambiguous = $true; TenantId = ''; TenantName = ''; Note = 'ambiguous'; Detail = "Similar tenants: $names" }
    }
    $win = $tied[0]
    return [pscustomobject]@{
        Ambiguous = $false
        TenantId = $win.TenantId
        TenantName = $win.TenantName
        Note = $win.Note
        Detail = ''
    }
}

function Get-XdrAppScore {
    param([string]$DisplayName)
    $n = ([string]$DisplayName).ToLowerInvariant()
    $score = 0
    if ($n.Contains('barracuda')) { $score += 4 }
    if ($n.Contains('xdr')) { $score += 4 }
    if ($n.Contains('o365') -or $n.Contains('office 365') -or $n.Contains('microsoft 365') -or $n.Contains('m365')) { $score += 2 }
    if ($n.Contains('monitor')) { $score += 1 }
    return $score
}

function ConvertTo-XdrUtcString {
    param($Value)
    if ($null -eq $Value) { return $null }
    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) { return $null }
    $dt = [datetime]$Value
    if ($dt.Kind -eq [System.DateTimeKind]::Unspecified) {
        $dt = [datetime]::SpecifyKind($dt, [System.DateTimeKind]::Utc)
    }
    return $dt.ToUniversalTime().ToString('o')
}

function Get-XdrSecretSummary {
    param($Creds)
    $items = @($Creds | Where-Object { $null -ne $_ })
    $now = [datetime]::UtcNow
    $active = @()
    $expired = @()
    foreach ($c in $items) {
        $endText = ConvertTo-XdrUtcString $c.endDateTime
        if (-not $endText) { continue }
        $end = [datetime]::Parse($endText).ToUniversalTime()
        if ($end -lt $now) { $expired += $c } else { $active += $c }
    }
    $pool = if ($active.Count -gt 0) { $active } else { $expired }
    $latest = $null
    if ($pool.Count -gt 0) {
        $latest = $pool | Sort-Object { [datetime](ConvertTo-XdrUtcString $_.endDateTime) } -Descending | Select-Object -First 1
    }
    [pscustomobject]@{
        secretCount       = @($items).Count
        activeSecretCount = @($active).Count
        latestSecretEnd   = if ($latest) { ConvertTo-XdrUtcString $latest.endDateTime } else { '' }
        latestSecretName  = if ($latest -and $latest.displayName) { [string]$latest.displayName } else { '' }
    }
}

function Get-XdrTenantToken {
    param([string]$TenantId)
    if (-not $script:XdrTokenCache) { $script:XdrTokenCache = @{} }
    $hit = $script:XdrTokenCache[$TenantId]
    if ($hit -and $hit.Exp -gt (Get-Date).AddMinutes(2) -and $hit.Token) {
        return [string]$hit.Token
    }
    $token = Get-GraphAppTokenFromWCM -TenantId $TenantId -Prefix EOA
    if (-not $token) {
        throw "No Graph token for tenant $TenantId. Check the XOA app registration and admin consent."
    }
    $script:XdrTokenCache[$TenantId] = @{ Token = [string]$token; Exp = (Get-Date).AddMinutes(50) }
    return [string]$token
}

function Get-XdrTenantApps {
    param([string]$TenantId)
    if ([string]::IsNullOrWhiteSpace($TenantId)) { throw 'tenantId is required' }
    $token = Get-XdrTenantToken -TenantId $TenantId
    $apps = Get-GraphPaged -Token $token -Uri 'https://graph.microsoft.com/v1.0/applications?$select=id,displayName,appId,passwordCredentials&$top=999'
    $rows = foreach ($a in @($apps)) {
        if ($null -eq $a) { continue }
        $summary = Get-XdrSecretSummary $a.passwordCredentials
        $score = Get-XdrAppScore ([string]$a.displayName)
        [ordered]@{
            applicationId     = [string]$a.id
            appId             = [string]$a.appId
            displayName       = [string]$a.displayName
            score             = $score
            suggested         = ($score -ge 8)
            secretCount       = $summary.secretCount
            activeSecretCount = $summary.activeSecretCount
            latestSecretEnd   = [string]$summary.latestSecretEnd
            latestSecretName  = [string]$summary.latestSecretName
        }
    }
    return @($rows | Sort-Object @{ Expression = { -not $_.suggested } }, displayName)
}

function Resolve-XdrApplication {
    param(
        [string]$Token,
        [string]$IdOrAppId
    )
    $id = ([string]$IdOrAppId).Trim()
    if ([string]::IsNullOrWhiteSpace($id)) { throw 'An app id is required.' }
    $select = 'id,appId,displayName,passwordCredentials'
    try {
        $byObject = Invoke-GraphGet -Token $Token -Uri "https://graph.microsoft.com/v1.0/applications/${id}?`$select=$select"
        if ($byObject -and $byObject.id) { return $byObject }
    } catch { }
    $filter = [uri]::EscapeDataString("appId eq '$id'")
    $page = Invoke-GraphGet -Token $Token -Uri "https://graph.microsoft.com/v1.0/applications?`$filter=$filter&`$select=$select"
    $hit = @($page.value) | Where-Object { $_ -and $_.id } | Select-Object -First 1
    if (-not $hit) { throw "No app registration with id $id in that tenant. Use the application (client) id or the object id." }
    return $hit
}

function Set-XdrClientAppFromGraph {
    param(
        $Client,
        [string]$ApplicationId
    )
    $token = Get-XdrTenantToken -TenantId $Client.tenantId
    $app = Resolve-XdrApplication -Token $token -IdOrAppId $ApplicationId
    $summary = Get-XdrSecretSummary $app.passwordCredentials
    $Client.applicationId = [string]$app.id
    $Client.appId = [string]$app.appId
    $Client.appDisplayName = [string]$app.displayName
    $Client.secretCount = $summary.secretCount
    $Client.activeSecretCount = $summary.activeSecretCount
    $Client.latestSecretEnd = [string]$summary.latestSecretEnd
    $Client.latestSecretName = [string]$summary.latestSecretName
    return $Client
}

function Get-XdrApplicationPasswords {
    param(
        [string]$Token,
        [string]$ApplicationId
    )
    $app = Invoke-GraphGet -Token $Token -Uri "https://graph.microsoft.com/v1.0/applications/${ApplicationId}?`$select=id,passwordCredentials"
    return @($app.passwordCredentials | Where-Object { $_ -and $_.keyId })
}

function Remove-XdrApplicationPassword {
    param(
        [string]$Token,
        [string]$ApplicationId,
        [string]$KeyId
    )
    Invoke-GraphJson -Token $Token -Method Post -Uri "https://graph.microsoft.com/v1.0/applications/$ApplicationId/removePassword" -Body @{ keyId = $KeyId } | Out-Null
}

function Get-XdrPasswordSortTime {
    param($Credential)
    foreach ($name in @('startDateTime', 'endDateTime')) {
        $text = ConvertTo-XdrUtcString $Credential.$name
        if ($text) { return [datetime]::Parse($text).ToUniversalTime() }
    }
    return [datetime]::MinValue
}

function Invoke-XdrSecretRotation {
    param(
        $Client,
        [string]$DisplayName
    )
    $token = Get-XdrTenantToken -TenantId $Client.tenantId
    $appObjectId = [string]$Client.applicationId
    $existing = @(Get-XdrApplicationPasswords -Token $token -ApplicationId $appObjectId)
    $freed = 0
    if ($existing.Count -ge 2) {
        $ordered = @($existing | Sort-Object { Get-XdrPasswordSortTime $_ })
        foreach ($old in @($ordered | Select-Object -SkipLast 1)) {
            Remove-XdrApplicationPassword -Token $token -ApplicationId $appObjectId -KeyId ([string]$old.keyId)
            $freed++
        }
    }
    $payload = @{
        passwordCredential = @{
            displayName = $DisplayName
            endDateTime = (Get-Date).ToUniversalTime().AddYears(1).ToString('o')
        }
    }
    try {
        $result = Invoke-GraphJson -Token $token -Method Post -Uri "https://graph.microsoft.com/v1.0/applications/$appObjectId/addPassword" -Body $payload
    } catch {
        if ($freed -gt 0) {
            throw "An older secret was removed so a new one could be added, then creating the secret failed. $($_.Exception.Message)"
        }
        throw
    }
    $newKey = [string]$result.keyId
    $removed = 0
    $failed = [System.Collections.Generic.List[string]]::new()
    $left = @(Get-XdrApplicationPasswords -Token $token -ApplicationId $appObjectId)
    foreach ($cred in $left) {
        $keyId = [string]$cred.keyId
        if ($keyId -eq $newKey) { continue }
        try {
            Remove-XdrApplicationPassword -Token $token -ApplicationId $appObjectId -KeyId $keyId
            $removed++
        } catch {
            $label = if ($cred.displayName) { [string]$cred.displayName } else { $keyId }
            $failed.Add("${label}: $($_.Exception.Message)")
        }
    }
    $warning = $null
    if ($failed.Count -gt 0) {
        $warning = "New secret created, but an old secret is still on the app. $($failed -join '; ')"
    }
    return [pscustomobject]@{
        Result  = $result
        Removed = $removed
        Warning = $warning
    }
}

function Invoke-XdrAppMatch {
    param($Client)
    $apps = @(Get-XdrTenantApps -TenantId $Client.tenantId)
    if ($Client.appLocked -and $Client.applicationId) {
        $chosen = @($apps | Where-Object { $_.applicationId -eq $Client.applicationId } | Select-Object -First 1)
        if ($chosen.Count -eq 0) {
            $Client.lastError = 'The app registration you set is no longer in this tenant.'
            $Client.status = 'error'
            return $Client
        }
        $one = $chosen[0]
        $Client.appId = [string]$one.appId
        $Client.appDisplayName = [string]$one.displayName
        $Client.secretCount = $one.secretCount
        $Client.activeSecretCount = $one.activeSecretCount
        $Client.latestSecretEnd = [string]$one.latestSecretEnd
        $Client.latestSecretName = [string]$one.latestSecretName
        if ($Client.status -eq 'error') { $Client.status = 'pending'; $Client.lastError = '' }
        return $Client
    }
    $ranked = @($apps | Where-Object { [int]$_.score -ge 8 } | Sort-Object score -Descending)
    if ($ranked.Count -eq 0) {
        $Client.applicationId = ''
        $Client.appId = ''
        $Client.appDisplayName = ''
        $Client.appMatch = 'none'
        $Client.appLocked = $false
        $Client.secretCount = 0
        $Client.activeSecretCount = 0
        $Client.latestSecretEnd = ''
        $Client.latestSecretName = ''
        $Client.lastError = 'No Barracuda XDR app registration found. Pick one or add it.'
        if ($Client.status -eq 'error') { $Client.status = 'pending' }
        return $Client
    }
    $topScore = [int]$ranked[0].score
    $tied = @($ranked | Where-Object { [int]$_.score -eq $topScore })
    if ($tied.Count -gt 1) {
        $Client.applicationId = ''
        $Client.appId = ''
        $Client.appDisplayName = ''
        $Client.appMatch = 'ambiguous'
        $Client.appLocked = $false
        $Client.secretCount = 0
        $Client.activeSecretCount = 0
        $Client.latestSecretEnd = ''
        $Client.latestSecretName = ''
        $names = @($tied | ForEach-Object { $_.displayName } | Select-Object -First 6) -join '; '
        $Client.lastError = "Several Barracuda XDR apps: $names"
        if ($Client.status -eq 'error') { $Client.status = 'pending' }
        return $Client
    }
    $best = $tied[0]
    $Client.applicationId = [string]$best.applicationId
    $Client.appId = [string]$best.appId
    $Client.appDisplayName = [string]$best.displayName
    $Client.appMatch = 'auto'
    $Client.appLocked = $false
    $Client.secretCount = $best.secretCount
    $Client.activeSecretCount = $best.activeSecretCount
    $Client.latestSecretEnd = [string]$best.latestSecretEnd
    $Client.latestSecretName = [string]$best.latestSecretName
    $Client.lastError = ''
    if ($Client.status -eq 'error') { $Client.status = 'pending' }
    return $Client
}

function Get-XdrImportNames {
    param([string]$Text)
    $names = [System.Collections.Generic.List[string]]::new()
    $seen = @{}
    foreach ($line in ($Text -split '\r?\n')) {
        $n = $line.Trim().Trim('"', "'", ',', ';')
        $n = [regex]::Replace($n, '^\d+[\.\)\-]\s*', '')
        $n = $n.Trim()
        if (-not $n) { continue }
        if ($n -match '^(?i)(client|clients|name|company|customer|display name)$') { continue }
        $key = Get-XdrMatchKey $n
        if (-not $key) { continue }
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $names.Add($n)
    }
    return @($names)
}

function Copy-XdrAppFromSibling {
    param($Client)
    if ([string]::IsNullOrWhiteSpace([string]$Client.tenantId)) { return $false }
    if (-not [string]::IsNullOrWhiteSpace([string]$Client.applicationId)) { return $false }
    $sib = @(Get-XdrClients | Where-Object {
        $_ -and [string]$_.id -ne [string]$Client.id -and [string]$_.tenantId -eq [string]$Client.tenantId -and -not [string]::IsNullOrWhiteSpace([string]$_.applicationId)
    } | Select-Object -First 1)
    if ($sib.Count -eq 0) { return $false }
    $s = $sib[0]
    $Client.applicationId = [string]$s.applicationId
    $Client.appId = [string]$s.appId
    $Client.appDisplayName = [string]$s.appDisplayName
    $Client.appMatch = 'shared'
    $Client.appLocked = $true
    $Client.secretCount = [int](Get-XdrField $s 'secretCount' 0)
    $Client.activeSecretCount = [int](Get-XdrField $s 'activeSecretCount' 0)
    $Client.latestSecretEnd = [string](Get-XdrField $s 'latestSecretEnd' '')
    $Client.latestSecretName = [string](Get-XdrField $s 'latestSecretName' '')
    $Client.lastError = ''
    if ([string]$s.status -eq 'generated') {
        $Client.status = 'generated'
        $Client.generatedAt = [string](Get-XdrField $s 'generatedAt' '')
        $Client.generatedSecretName = [string](Get-XdrField $s 'generatedSecretName' '')
    } elseif ([string]$Client.status -eq 'error') {
        $Client.status = 'pending'
    }
    return $true
}

function Update-XdrStoredClient {
    param(
        $Client,
        [switch]$ShareApp,
        [switch]$ShareRotation
    )
    $Client.updatedAt = (Get-Date).ToUniversalTime().ToString('o')
    $record = ConvertTo-XdrRecord $Client
    $all = @(Get-XdrClients)
    $found = $false
    $out = foreach ($c in $all) {
        $row = ConvertTo-XdrRecord $c
        if ([string]$row.id -eq [string]$record.id) {
            $found = $true
            $record
            continue
        }
        $sameTenant = -not [string]::IsNullOrWhiteSpace([string]$record.tenantId) -and [string]$row.tenantId -eq [string]$record.tenantId
        if ($sameTenant -and ($ShareApp -or $ShareRotation)) {
            if ($ShareApp) {
                $row.applicationId = [string]$record.applicationId
                $row.appId = [string]$record.appId
                $row.appDisplayName = [string]$record.appDisplayName
                $row.appMatch = if ([string]$record.applicationId) { 'shared' } else { 'none' }
                $row.appLocked = -not [string]::IsNullOrWhiteSpace([string]$record.applicationId)
                $row.secretCount = $record.secretCount
                $row.activeSecretCount = $record.activeSecretCount
                $row.latestSecretEnd = [string]$record.latestSecretEnd
                $row.latestSecretName = [string]$record.latestSecretName
                if (-not $ShareRotation) {
                    if ([string]$record.applicationId -and [string]$row.status -eq 'error') {
                        $row.status = 'pending'
                        $row.lastError = ''
                    } elseif (-not [string]$record.applicationId) {
                        $row.lastError = ''
                        if ([string]$row.status -eq 'generated') { $row.status = 'pending'; $row.generatedAt = ''; $row.generatedSecretName = '' }
                    }
                }
            }
            if ($ShareRotation) {
                $row.status = [string]$record.status
                $row.lastError = [string]$record.lastError
                $row.generatedAt = [string]$record.generatedAt
                $row.generatedSecretName = [string]$record.generatedSecretName
                $row.appLocked = $true
            }
            $row.updatedAt = [string]$record.updatedAt
        }
        $row
    }
    if (-not $found) { $out = @($out) + @($record) }
    Save-XdrClients @($out)
    return $record
}

function Get-XdrSeedLines {
    $candidates = @(
        (Join-Path $script:RunnerRoot 'www\xdr-clients.txt')
        (Join-Path $script:RunnerRoot 'xdr-clients.txt')
    )
    foreach ($p in $candidates) {
        if (-not (Test-Path -LiteralPath $p)) { continue }
        return @([System.IO.File]::ReadAllLines($p) | Where-Object {
            $_ -and -not $_.TrimStart().StartsWith('#') -and -not $_.StartsWith('name|')
        })
    }
    return @()
}

function Initialize-XdrSeed {
    $path = Get-XdrListPath
    if (Test-Path -LiteralPath $path) {
        $len = (Get-Item -LiteralPath $path).Length
        if ($len -gt 20) { return }
    }
    $lines = @(Get-XdrSeedLines)
    if ($lines.Count -eq 0) { return }
    $tenants = @()
    try { $tenants = @(Get-XdrTenants) } catch { $tenants = @() }
    $now = (Get-Date).ToUniversalTime().ToString('o')
    $clients = foreach ($line in $lines) {
        $parts = $line.Split('|')
        $name = $parts[0].Trim()
        if (-not $name) { continue }
        $code = ''
        if ($parts.Count -gt 1) { $code = $parts[1].Trim() }
        $match = Find-XdrTenantMatch -Name $name -Code $code -Tenants $tenants
        ConvertTo-XdrRecord ([ordered]@{
            id          = [guid]::NewGuid().ToString('N')
            name        = $name
            code        = $code
            tenantId    = $match.TenantId
            tenantName  = $match.TenantName
            tenantMatch = $match.Note
            matchDetail = $match.Detail
            status      = 'pending'
            updatedAt   = $now
        })
    }
    Save-XdrClients @($clients)
}

function Handle-XdrApi {
    param(
        [System.Net.HttpListenerRequest]$Request,
        [System.Net.HttpListenerResponse]$Response,
        [string]$Method,
        [string]$Path
    )
    if ($Path -ne '/api/xdr' -and $Path -notlike '/api/xdr/*') { return $false }
    $mutex = [System.Threading.Mutex]::new($false, 'EntraSecretRotateXdrList')
    $owned = $false
    try {
        try { $owned = $mutex.WaitOne() } catch [System.Threading.AbandonedMutexException] { $owned = $true }
    try {
        if ($Method -eq 'GET' -and $Path -eq '/api/xdr/list') {
            Write-JsonResponse -Response $Response -Body @{
                clients = @(Get-XdrClients)
                tenants = @(Get-XdrTenants)
            }
            return $true
        }

        if ($Method -eq 'GET' -and $Path -eq '/api/xdr/apps') {
            $tid = [string]$Request.QueryString['tenantId']
            if ([string]::IsNullOrWhiteSpace($tid)) { throw 'tenantId is required' }
            Write-JsonResponse -Response $Response -Body @{ apps = @(Get-XdrTenantApps -TenantId $tid) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/import') {
            $body = Get-RequestBodyObject -Request $Request
            $text = [string]$body.text
            $incoming = @(Get-XdrImportNames $text)
            $existing = @(Get-XdrClients)
            $known = @{}
            foreach ($c in $existing) {
                $k = Get-XdrMatchKey ([string]$c.name)
                if ($k) { $known[$k] = $true }
            }
            $tenants = @(Get-XdrTenants)
            $added = 0
            $skipped = [System.Collections.Generic.List[string]]::new()
            $now = (Get-Date).ToUniversalTime().ToString('o')
            foreach ($name in $incoming) {
                $key = Get-XdrMatchKey $name
                if ($known.ContainsKey($key)) { $skipped.Add($name); continue }
                $known[$key] = $true
                $match = Find-XdrTenantMatch -Name $name -Code '' -Tenants $tenants
                $existing += ConvertTo-XdrRecord ([ordered]@{
                    id           = [guid]::NewGuid().ToString('N')
                    name         = $name
                    tenantId     = $match.TenantId
                    tenantName   = $match.TenantName
                    tenantLocked = $false
                    tenantMatch  = $match.Note
                    matchDetail  = $match.Detail
                    status       = 'pending'
                    updatedAt    = $now
                })
                $added++
            }
            Save-XdrClients @($existing)
            Write-JsonResponse -Response $Response -Body @{
                ok      = $true
                added   = $added
                skipped = @($skipped)
                clients = @(Get-XdrClients)
            }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/rematch-tenants') {
            $tenants = @(Get-XdrTenants)
            $out = foreach ($c in @(Get-XdrClients)) {
                $rec = ConvertTo-XdrRecord $c
                if ($rec.tenantLocked) { $rec; continue }
                $match = Find-XdrTenantMatch -Name $rec.name -Code ([string]$rec.code) -Tenants $tenants
                $tenantChanged = [string]$rec.tenantId -ne [string]$match.TenantId
                $rec.tenantId = $match.TenantId
                $rec.tenantName = $match.TenantName
                $rec.tenantMatch = $match.Note
                $rec.matchDetail = $match.Detail
                if ($tenantChanged) {
                    $rec.applicationId = ''
                    $rec.appId = ''
                    $rec.appDisplayName = ''
                    $rec.appMatch = 'none'
                    $rec.appLocked = $false
                    $rec.secretCount = 0
                    $rec.activeSecretCount = 0
                    $rec.latestSecretEnd = ''
                    $rec.latestSecretName = ''
                }
                $rec.updatedAt = (Get-Date).ToUniversalTime().ToString('o')
                $rec
            }
            Save-XdrClients @($out)
            Write-JsonResponse -Response $Response -Body @{ ok = $true; clients = @(Get-XdrClients) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/client') {
            $body = Get-RequestBodyObject -Request $Request
            $name = ([string]$body.name).Trim()
            if ([string]::IsNullOrWhiteSpace($name)) { throw 'name is required' }
            $tenants = @(Get-XdrTenants)
            $code = ''
            if ($body.PSObject.Properties['code']) { $code = ([string]$body.code).Trim() }
            $rec = ConvertTo-XdrRecord ([ordered]@{
                id        = [guid]::NewGuid().ToString('N')
                name      = $name
                code      = $code
                status    = 'pending'
                updatedAt = (Get-Date).ToUniversalTime().ToString('o')
            })
            $sentTenant = $false
            if ($body.PSObject.Properties['tenantId'] -and -not [string]::IsNullOrWhiteSpace([string]$body.tenantId)) {
                $sentTenant = $true
                $tid = [string]$body.tenantId
                $knownTenant = @($tenants | Where-Object { $_.tenantId -eq $tid } | Select-Object -First 1)
                if ($knownTenant.Count -eq 0) { throw "No saved XOA app for tenant $tid." }
                $rec.tenantId = $tid
                $rec.tenantName = [string]$knownTenant[0].displayName
                if ([string]::IsNullOrWhiteSpace($rec.tenantName)) { $rec.tenantName = [string]$knownTenant[0].displayText }
                $rec.tenantLocked = $true
                $rec.tenantMatch = 'manual'
                $rec.matchDetail = ''
            } else {
                $match = Find-XdrTenantMatch -Name $name -Code $code -Tenants $tenants
                $rec.tenantId = $match.TenantId
                $rec.tenantName = $match.TenantName
                $rec.tenantMatch = $match.Note
                $rec.matchDetail = $match.Detail
            }
            if ($sentTenant -and $body.PSObject.Properties['applicationId'] -and -not [string]::IsNullOrWhiteSpace([string]$body.applicationId)) {
                Set-XdrClientAppFromGraph -Client $rec -ApplicationId ([string]$body.applicationId) | Out-Null
                $rec.appLocked = $true
                $rec.appMatch = 'manual'
                $rec.lastError = ''
            } elseif ($rec.tenantId) {
                Copy-XdrAppFromSibling -Client $rec | Out-Null
            }
            $shareApp = -not [string]::IsNullOrWhiteSpace([string]$rec.applicationId)
            $saved = Update-XdrStoredClient $rec -ShareApp:$shareApp
            Write-JsonResponse -Response $Response -Body @{ ok = $true; client = $saved; clients = @(Get-XdrClients) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/client/update') {
            $body = Get-RequestBodyObject -Request $Request
            $id = [string]$body.id
            if ([string]::IsNullOrWhiteSpace($id)) { throw 'id is required' }
            $current = @(Get-XdrClients | Where-Object { [string]$_.id -eq $id } | Select-Object -First 1)
            if ($current.Count -eq 0) { throw 'Client not found on the list.' }
            $rec = ConvertTo-XdrRecord $current[0]
            if ($body.PSObject.Properties['name'] -and -not [string]::IsNullOrWhiteSpace([string]$body.name)) {
                $rec.name = ([string]$body.name).Trim()
            }
            $tenantChanged = $false
            if ($body.PSObject.Properties['tenantId']) {
                $tid = [string]$body.tenantId
                if ($tid -ne [string]$rec.tenantId) { $tenantChanged = $true }
                if ([string]::IsNullOrWhiteSpace($tid)) {
                    $rec.tenantId = ''
                    $rec.tenantName = ''
                    $rec.tenantLocked = $false
                    $rec.tenantMatch = 'none'
                    $rec.matchDetail = ''
                } else {
                    $knownTenant = @(Get-XdrTenants | Where-Object { $_.tenantId -eq $tid } | Select-Object -First 1)
                    if ($knownTenant.Count -eq 0) { throw "No saved XOA app for tenant $tid." }
                    $rec.tenantId = $tid
                    $rec.tenantName = [string]$knownTenant[0].displayName
                    if ([string]::IsNullOrWhiteSpace($rec.tenantName)) { $rec.tenantName = [string]$knownTenant[0].displayText }
                    $rec.tenantLocked = $true
                    $rec.tenantMatch = 'manual'
                    $rec.matchDetail = ''
                }
            }
            if ($tenantChanged) {
                $rec.applicationId = ''
                $rec.appId = ''
                $rec.appDisplayName = ''
                $rec.appMatch = 'none'
                $rec.appLocked = $false
                $rec.secretCount = 0
                $rec.activeSecretCount = 0
                $rec.latestSecretEnd = ''
                $rec.latestSecretName = ''
            }
            $shareApp = $false
            if ($body.PSObject.Properties['applicationId']) {
                $shareApp = $true
                $appObj = [string]$body.applicationId
                if ([string]::IsNullOrWhiteSpace($appObj)) {
                    $rec.applicationId = ''
                    $rec.appId = ''
                    $rec.appDisplayName = ''
                    $rec.appMatch = 'none'
                    $rec.appLocked = $false
                    $rec.secretCount = 0
                    $rec.activeSecretCount = 0
                    $rec.latestSecretEnd = ''
                    $rec.latestSecretName = ''
                } else {
                    if ([string]::IsNullOrWhiteSpace($rec.tenantId)) { throw 'Pick a tenant before adding an app registration.' }
                    Set-XdrClientAppFromGraph -Client $rec -ApplicationId $appObj | Out-Null
                    $rec.appLocked = $true
                    $rec.appMatch = 'manual'
                    $rec.lastError = ''
                    if ($rec.status -eq 'error') { $rec.status = 'pending' }
                }
            } elseif ($rec.tenantId -and [string]::IsNullOrWhiteSpace([string]$rec.applicationId)) {
                if (Copy-XdrAppFromSibling -Client $rec) { $shareApp = $true }
            }
            $saved = Update-XdrStoredClient $rec -ShareApp:$shareApp
            Write-JsonResponse -Response $Response -Body @{ ok = $true; client = $saved; clients = @(Get-XdrClients) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/client/remove') {
            $body = Get-RequestBodyObject -Request $Request
            $id = [string]$body.id
            $left = @(Get-XdrClients | Where-Object { [string]$_.id -ne $id })
            Save-XdrClients $left
            Write-JsonResponse -Response $Response -Body @{ ok = $true; clients = @(Get-XdrClients) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/match-app') {
            $body = Get-RequestBodyObject -Request $Request
            $id = [string]$body.id
            $current = @(Get-XdrClients | Where-Object { [string]$_.id -eq $id } | Select-Object -First 1)
            if ($current.Count -eq 0) { throw 'Client not found on the list.' }
            $rec = ConvertTo-XdrRecord $current[0]
            if ([string]::IsNullOrWhiteSpace($rec.tenantId)) { throw 'Match a tenant before matching an app registration.' }
            if ([string]::IsNullOrWhiteSpace([string]$rec.applicationId)) {
                Copy-XdrAppFromSibling -Client $rec | Out-Null
            }
            try {
                Invoke-XdrAppMatch -Client $rec | Out-Null
            } catch {
                $rec.status = 'error'
                $rec.lastError = $_.Exception.Message
                Update-XdrStoredClient $rec | Out-Null
                throw
            }
            $shareApp = -not [string]::IsNullOrWhiteSpace([string]$rec.applicationId)
            $saved = Update-XdrStoredClient $rec -ShareApp:$shareApp
            Write-JsonResponse -Response $Response -Body @{ ok = $true; client = $saved; clients = @(Get-XdrClients) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/generate') {
            $body = Get-RequestBodyObject -Request $Request
            $id = [string]$body.id
            $current = @(Get-XdrClients | Where-Object { [string]$_.id -eq $id } | Select-Object -First 1)
            if ($current.Count -eq 0) { throw 'Client not found on the list.' }
            $rec = ConvertTo-XdrRecord $current[0]
            if ([string]::IsNullOrWhiteSpace($rec.tenantId) -or [string]::IsNullOrWhiteSpace($rec.applicationId)) {
                throw 'Pick a tenant and an app registration before generating a secret.'
            }
            $displayName = Get-SecretDisplayName
            $removed = 0
            $warning = $null
            try {
                $rotation = Invoke-XdrSecretRotation -Client $rec -DisplayName $displayName
                $result = $rotation.Result
                $removed = [int]$rotation.Removed
                $warning = $rotation.Warning
                Set-XdrClientAppFromGraph -Client $rec -ApplicationId $rec.applicationId | Out-Null
                $rec.status = 'generated'
                $rec.lastError = if ($warning) { [string]$warning } else { '' }
                $rec.generatedAt = (Get-Date).ToUniversalTime().ToString('o')
                $rec.generatedSecretName = $displayName
                $rec.appLocked = $true
            } catch {
                $rec.status = 'error'
                $rec.lastError = $_.Exception.Message
                Update-XdrStoredClient $rec | Out-Null
                throw
            }
            $saved = Update-XdrStoredClient $rec -ShareApp -ShareRotation
            Write-JsonResponse -Response $Response -Body @{
                ok          = $true
                displayName = $displayName
                secretText  = $result.secretText
                keyId       = $result.keyId
                endDateTime = $result.endDateTime
                removed     = $removed
                warning     = $warning
                client      = $saved
                clients     = @(Get-XdrClients)
            }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/reload-seed') {
            $existing = @(Get-XdrClients)
            $known = @{}
            foreach ($c in $existing) {
                $k = Get-XdrMatchKey ([string]$c.name)
                if ($k) { $known[$k] = $true }
            }
            $tenants = @()
            try { $tenants = @(Get-XdrTenants) } catch { $tenants = @() }
            $added = 0
            $now = (Get-Date).ToUniversalTime().ToString('o')
            foreach ($line in @(Get-XdrSeedLines)) {
                $parts = $line.Split('|')
                $name = $parts[0].Trim()
                $key = Get-XdrMatchKey $name
                if (-not $key -or $known.ContainsKey($key)) { continue }
                $known[$key] = $true
                $code = ''
                if ($parts.Count -gt 1) { $code = $parts[1].Trim() }
                $match = Find-XdrTenantMatch -Name $name -Code $code -Tenants $tenants
                $existing += ConvertTo-XdrRecord ([ordered]@{
                    id          = [guid]::NewGuid().ToString('N')
                    name        = $name
                    code        = $code
                    tenantId    = $match.TenantId
                    tenantName  = $match.TenantName
                    tenantMatch = $match.Note
                    matchDetail = $match.Detail
                    status      = 'pending'
                    updatedAt   = $now
                })
                $added++
            }
            Save-XdrClients @($existing)
            Write-JsonResponse -Response $Response -Body @{ ok = $true; added = $added; clients = @(Get-XdrClients) }
            return $true
        }

        if ($Method -eq 'POST' -and $Path -eq '/api/xdr/clear') {
            $body = Get-RequestBodyObject -Request $Request
            if ([string]$body.confirm -ne 'clear') { throw 'confirm must be "clear".' }
            Save-XdrClients @()
            Write-JsonResponse -Response $Response -Body @{ ok = $true; clients = @() }
            return $true
        }

        Write-JsonResponse -Response $Response -Body @{ error = "Not found: $Method $Path" } -StatusCode 404
        return $true
    } catch {
        $msg = $_.Exception.Message
        if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
            $detail = [string]$_.ErrorDetails.Message
            if ($detail -and $msg -notlike "*$detail*") { $msg = "$msg $detail" }
        }
        Write-JsonResponse -Response $Response -Body @{ error = $msg } -StatusCode 400
        return $true
    }
    } finally {
        if ($owned) { $mutex.ReleaseMutex() }
        $mutex.Dispose()
    }
}

function Get-EsrXoaRoot {
    $root = [string]$env:ESR_XOA_ROOT
    if ([string]::IsNullOrWhiteSpace($root)) {
        $root = Join-Path (Split-Path $script:RunnerRoot -Parent) 'exchangeonlineanalyzer'
        if (-not (Test-Path (Join-Path $root 'Start-NewGraphInboxRulesApp.ps1'))) {
            $sibling = Join-Path (Split-Path (Split-Path $script:RunnerRoot -Parent) -Parent) 'exchangeonlineanalyzer'
            if (Test-Path (Join-Path $sibling 'Start-NewGraphInboxRulesApp.ps1')) { $root = $sibling }
        }
    }
    $launcher = Join-Path $root 'Start-NewGraphInboxRulesApp.ps1'
    if (-not (Test-Path -LiteralPath $launcher)) {
        throw "XOA app-registration script was not found. Set ESR_XOA_ROOT. Looked for $launcher."
    }
    return $root
}

function Get-EsrGraphAppJobPath {
    return (Join-Path (Join-Path $script:RunnerRoot 'data') 'graph-app-job.json')
}

function Read-EsrGraphAppJob {
    $path = Get-EsrGraphAppJobPath
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $raw = [System.IO.File]::ReadAllText($path)
    if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
    return ($raw | ConvertFrom-Json)
}

function Write-EsrGraphAppJob {
    param($Job)
    $path = Get-EsrGraphAppJobPath
    $dir = Split-Path -Parent $path
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $json = $Job | ConvertTo-Json -Depth 4
    [System.IO.File]::WriteAllText($path, $json, [Text.UTF8Encoding]::new($false))
}

function Test-EsrProcessRunning {
    param([int]$ProcessId)
    if ($ProcessId -le 0) { return $false }
    try {
        $proc = Get-Process -Id $ProcessId -ErrorAction Stop
        return -not $proc.HasExited
    } catch {
        return $false
    }
}

function Get-EsrGraphAppJobView {
    $job = Read-EsrGraphAppJob
    if (-not $job) { return @{ running = $false } }
    $pidValue = 0
    try { $pidValue = [int]$job.processId } catch { $pidValue = 0 }
    $running = Test-EsrProcessRunning -ProcessId $pidValue
    $deviceCode = [string]$job.userCode
    $deviceUrl = if ($job.verificationUri) { [string]$job.verificationUri } else { 'https://login.microsoft.com/device' }
    $message = $null
    $logPath = [string]$job.logPath
    $deviceFile = if ($logPath) { $logPath -replace '-last\.log$', '-device.json' } else { $null }
    if ($deviceFile -and (Test-Path -LiteralPath $deviceFile)) {
        try {
            $pending = [System.IO.File]::ReadAllText($deviceFile) | ConvertFrom-Json
            if ($pending.user_code) { $deviceCode = [string]$pending.user_code }
            if ($pending.verification_uri) { $deviceUrl = [string]$pending.verification_uri }
        } catch { }
    }
    if ($logPath -and (Test-Path -LiteralPath $logPath)) {
        try {
            $lines = @(Get-Content -LiteralPath $logPath -Tail 40 -ErrorAction Stop)
            foreach ($line in $lines) {
                $text = [string]$line
                if ($text -match '(?i)secret\s*:') { continue }
                $trim = $text.Trim()
                if ($trim -match '[A-Za-z]{3,}') { $message = $trim }
            }
        } catch { }
    }
    $result = $null
    $resultPath = [string]$job.resultPath
    if (-not $running -and $resultPath -and (Test-Path -LiteralPath $resultPath)) {
        try {
            $raw = [System.IO.File]::ReadAllText($resultPath) | ConvertFrom-Json
            $result = @{
                tenantId    = [string]$raw.TenantId
                displayName = [string]$raw.TenantDisplayName
                clientId    = [string]$raw.ClientId
                wcmSaved    = [bool]$raw.WcmSaved
                wcmError    = [string]$raw.WcmError
                updated     = [bool]$raw.UpdatedExisting
                scriptError = [string]$raw.ScriptError
            }
        } catch { }
    }
    return @{
        running    = $running
        processId  = $pidValue
        deviceCode = $deviceCode
        deviceUrl  = $deviceUrl
        message    = $message
        update     = [bool]$job.updateExisting
        result     = $result
    }
}

function Start-EsrGraphAppSignIn {
    param(
        [string]$TenantId,
        [switch]$UpdateExisting
    )
    $current = Get-EsrGraphAppJobView
    if ($current.running) {
        $current.started = $true
        $current.alreadyRunning = $true
        return $current
    }
    $root = Get-EsrXoaRoot
    $jobId = [guid]::NewGuid().ToString('D')
    $outcome = Invoke-GraphAppCreateWithWcmSave -ProjectRoot $root -TenantId $TenantId -UpdateExisting:$UpdateExisting -NoWait -JobId $jobId
    $record = [ordered]@{
        processId       = [int]$outcome.ProcessId
        resultPath      = [string]$outcome.ResultPath
        logPath         = [string]$outcome.LogPath
        userCode        = [string]$outcome.UserCode
        verificationUri = [string]$outcome.VerificationUri
        updateExisting  = [bool]$UpdateExisting
        startedAt       = (Get-Date).ToUniversalTime().ToString('o')
    }
    Write-EsrGraphAppJob $record
    $view = Get-EsrGraphAppJobView
    $view.started = $true
    return $view
}

function Stop-EsrGraphAppSignIn {
    $job = Read-EsrGraphAppJob
    if ($job) {
        $pidValue = 0
        try { $pidValue = [int]$job.processId } catch { $pidValue = 0 }
        if ($pidValue -gt 0) {
            try { Stop-Process -Id $pidValue -Force -ErrorAction SilentlyContinue } catch { }
        }
    }
    $path = Get-EsrGraphAppJobPath
    if (Test-Path -LiteralPath $path) {
        Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
    }
    return @{ running = $false; cancelled = $true }
}

function Handle-Api {
    param(
        [System.Net.HttpListenerContext]$Context
    )
    $req = $Context.Request
    $res = $Context.Response
    $path = $req.Url.AbsolutePath.TrimEnd('/')
    if ([string]::IsNullOrWhiteSpace($path)) { $path = '/' }
    $method = $req.HttpMethod.ToUpperInvariant()
    if ($env:ESR_TEST_HOLD_MS -match '^\d+$') {
        Start-Sleep -Milliseconds ([int]$env:ESR_TEST_HOLD_MS)
    }

    try {
        if ($method -eq 'GET' -and ($path -eq '' -or $path -eq '/')) {
            $htmlPath = Join-Path $script:RunnerRoot 'www\index.html'
            $bytes = [System.IO.File]::ReadAllBytes($htmlPath)
            Write-BytesResponse -Response $res -Bytes $bytes -ContentType 'text/html; charset=utf-8'
            return
        }

        if ($method -eq 'GET' -and $path -eq '/xdr') {
            $htmlPath = Join-Path $script:RunnerRoot 'www\xdr.html'
            $bytes = [System.IO.File]::ReadAllBytes($htmlPath)
            Write-BytesResponse -Response $res -Bytes $bytes -ContentType 'text/html; charset=utf-8'
            return
        }

        if ($method -eq 'GET' -and $path -match '^/(app\.(js|css)|xdr\.js|favicon\.svg)$') {
            $file = Join-Path $script:RunnerRoot ("www\" + $Matches[0].TrimStart('/'))
            if (-not (Test-Path -LiteralPath $file)) {
                Write-JsonResponse -Response $res -Body @{ error = 'Not found' } -StatusCode 404
                return
            }
            $bytes = [System.IO.File]::ReadAllBytes($file)
            $ct = switch -Regex ($path) {
                '\.js$' { 'application/javascript; charset=utf-8' }
                '\.css$' { 'text/css; charset=utf-8' }
                '\.svg$' { 'image/svg+xml' }
                default { 'application/octet-stream' }
            }
            Write-BytesResponse -Response $res -Bytes $bytes -ContentType $ct
            return
        }

        if ($method -eq 'GET' -and $path -eq '/api/lab-users') {
            Write-JsonResponse -Response $res -Body @{ ok = $true; users = @(Get-LabUsers) }
            return
        }
        if ($method -eq 'POST' -and $path -eq '/api/lab-users') {
            $body = Get-RequestBodyObject -Request $req
            $saved = Save-LabUser -Name ([string]$body.name) -Email ([string]$body.email) -MemberIdentifier ([string]$body.memberIdentifier) -Id ([string]$body.id)
            Write-JsonResponse -Response $res -Body @{ ok = $true; user = $saved; users = @(Get-LabUsers) }
            return
        }
        if ($method -eq 'POST' -and $path -eq '/api/lab-users/delete') {
            $body = Get-RequestBodyObject -Request $req
            Remove-LabUser -Id ([string]$body.id)
            Write-JsonResponse -Response $res -Body @{ ok = $true; users = @(Get-LabUsers) }
            return
        }
        if ($method -eq 'GET' -and $path -eq '/api/health') {
            Write-JsonResponse -Response $res -Body @{
                ok      = $true
                version = '1.0.0-web'
                public  = $script:PublicUrl
            }
            return
        }

        if ($method -eq 'GET' -and $path -eq '/api/tenants') {
            $list = @(Get-WCMTenantListWithNames -Prefix EOA -SkipGraphLookup -ErrorAction Stop)
            $rows = foreach ($t in $list) {
                [pscustomobject]@{
                    tenantId    = $t.TenantId
                    displayName = $t.DisplayName
                    displayText = $t.DisplayText
                }
            }
            Write-JsonResponse -Response $res -Body @{ tenants = @($rows) }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/tenants/shared') {
            $body = Get-RequestBodyObject -Request $req
            $tid = ([string]$body.tenantId).Trim()
            $cid = ([string]$body.clientId).Trim()
            $secret = [string]$body.clientSecret
            $name = ([string]$body.displayName).Trim()
            $tidGuid = [guid]::Empty
            $cidGuid = [guid]::Empty
            if (-not [guid]::TryParse($tid, [ref]$tidGuid)) { throw 'Tenant id must be a GUID.' }
            if (-not [guid]::TryParse($cid, [ref]$cidGuid)) { throw 'Application (client) id must be a GUID.' }
            if ([string]::IsNullOrWhiteSpace($secret)) { throw 'Client secret is required.' }
            $tid = $tidGuid.ToString()
            $cid = $cidGuid.ToString()
            Save-GraphAppCredentialToWCM -TenantId $tid -ClientId $cid -ClientSecret $secret -TenantDisplayName $name -Prefix EOA
            $tokenOk = $false
            $warning = $null
            try {
                $token = Get-GraphAppTokenFromWCM -TenantId $tid -Prefix EOA
                if ($token) {
                    $tokenOk = $true
                    if ([string]::IsNullOrWhiteSpace($name)) {
                        try {
                            $org = Invoke-GraphGet -Token $token -Uri 'https://graph.microsoft.com/v1.0/organization?$select=displayName'
                            if ($org.value -and $org.value[0].displayName) {
                                $name = [string]$org.value[0].displayName
                                Save-GraphAppCredentialToWCM -TenantId $tid -ClientId $cid -ClientSecret $secret -TenantDisplayName $name -Prefix EOA
                            }
                        } catch { }
                    }
                } else {
                    $warning = 'Saved for XOA, but Graph did not issue a token. Check the secret and admin consent.'
                }
            } catch {
                $warning = $_.Exception.Message
            }
            $secret = $null
            Write-JsonResponse -Response $res -Body @{
                ok          = $true
                tokenOk     = $tokenOk
                warning     = $warning
                tenantId    = $tid
                clientId    = $cid
                displayName = $name
                tenants     = @(Get-XdrTenants)
            }
            return
        }

        if ($method -eq 'GET' -and $path -eq '/api/graph-app/job') {
            [System.Threading.Monitor]::Enter($script:XdrGate)
            try {
                Write-JsonResponse -Response $res -Body (Get-EsrGraphAppJobView)
            } finally {
                [System.Threading.Monitor]::Exit($script:XdrGate)
            }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/graph-app/cancel') {
            [System.Threading.Monitor]::Enter($script:XdrGate)
            try {
                $view = Stop-EsrGraphAppSignIn
            } finally {
                [System.Threading.Monitor]::Exit($script:XdrGate)
            }
            Write-JsonResponse -Response $res -Body $view
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/graph-app/sign-in') {
            $body = Get-RequestBodyObject -Request $req
            $tid = if ($body -and $body.tenantId) { ([string]$body.tenantId).Trim() } else { '' }
            if (-not [string]::IsNullOrWhiteSpace($tid)) {
                $tidGuid = [guid]::Empty
                if (-not [guid]::TryParse($tid, [ref]$tidGuid)) { throw 'Tenant id must be a GUID.' }
                $tid = $tidGuid.ToString()
            }
            $update = $false
            if ($body -and $null -ne $body.update) { $update = [bool]$body.update }
            [System.Threading.Monitor]::Enter($script:XdrGate)
            try {
                $view = Start-EsrGraphAppSignIn -TenantId $tid -UpdateExisting:$update
            } finally {
                [System.Threading.Monitor]::Exit($script:XdrGate)
            }
            Write-JsonResponse -Response $res -Body $view
            return
        }

        if ($path -eq '/api/xdr' -or $path -like '/api/xdr/*') {
            [System.Threading.Monitor]::Enter($script:XdrGate)
            try {
                if (Handle-XdrApi -Request $req -Response $res -Method $method -Path $path) { return }
            } finally {
                [System.Threading.Monitor]::Exit($script:XdrGate)
            }
        }

        $session = Get-OrCreateSession -Request $req -Response $res
        [System.Threading.Monitor]::Enter($session.Gate)
        try {

        if ($method -eq 'GET' -and $path -eq '/api/status') {
            Write-JsonResponse -Response $res -Body @{
                connected = [bool]$session.TenantId
                tenantId  = $session.TenantId
                orgName  = $session.OrgName
            }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/connect') {
            $body = Get-RequestBodyObject -Request $req
            $tid = [string]$body.tenantId
            if ([string]::IsNullOrWhiteSpace($tid)) { throw 'tenantId is required' }
            $token = Get-GraphAppTokenFromWCM -TenantId $tid -Prefix EOA
            if (-not $token) { throw "No token for tenant $tid. Create/update the Graph app in XOA first." }
            $session.TenantId = $tid
            $session.Token = $token
            $session.TokenExp = (Get-Date).AddMinutes(50)
            $orgName = $null
            try {
                $org = Invoke-GraphGet -Token $token -Uri 'https://graph.microsoft.com/v1.0/organization?$select=displayName'
                if ($org.value -and $org.value[0].displayName) { $orgName = [string]$org.value[0].displayName }
            } catch { }
            $session.OrgName = $orgName
            Write-JsonResponse -Response $res -Body @{
                ok       = $true
                tenantId = $tid
                orgName = $orgName
            }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/disconnect') {
            $session.TenantId = $null
            $session.Token = $null
            $session.TokenExp = [datetime]::MinValue
            $session.OrgName = $null
            Write-JsonResponse -Response $res -Body @{ ok = $true }
            return
        }

        if ($method -eq 'GET' -and $path -eq '/api/apps/expired') {
            $token = Ensure-SessionToken -Session $session
            $apps = Get-GraphPaged -Token $token -Uri 'https://graph.microsoft.com/v1.0/applications?$select=id,displayName,appId,passwordCredentials&$top=999'
            $now = [datetime]::UtcNow
            $expired = [System.Collections.Generic.List[object]]::new()
            foreach ($app in $apps) {
                $creds = @($app.passwordCredentials)
                if ($creds.Count -eq 0) { continue }
                $old = $creds | Where-Object { $_.endDateTime -and ([datetime]$_.endDateTime) -lt $now } | Sort-Object { [datetime]$_.endDateTime }
                if (-not $old -or @($old).Count -eq 0) { continue }
                $oldest = @($old)[0]
                $expired.Add([pscustomobject]@{
                    applicationId = $app.id
                    appId         = $app.appId
                    displayName   = $app.displayName
                    endDate       = ([datetime]$oldest.endDateTime).ToString('o')
                    expiredCount  = @($old).Count
                })
            }
            $sorted = $expired | Sort-Object displayName
            Write-JsonResponse -Response $res -Body @{ apps = @($sorted) }
            return
        }

        if ($method -eq 'GET' -and $path -eq '/api/apps') {
            $token = Ensure-SessionToken -Session $session
            $q = [string]$req.QueryString['q']
            $apps = Get-GraphPaged -Token $token -Uri 'https://graph.microsoft.com/v1.0/applications?$select=id,displayName,appId&$top=999'
            $rows = foreach ($a in ($apps | Sort-Object displayName)) {
                if ($q -and $a.displayName -and ($a.displayName.ToLowerInvariant().IndexOf($q.ToLowerInvariant()) -lt 0)) { continue }
                [pscustomobject]@{
                    applicationId = $a.id
                    appId         = $a.appId
                    displayName   = $a.displayName
                }
            }
            Write-JsonResponse -Response $res -Body @{ apps = @($rows) }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/secrets/generate') {
            $token = Ensure-SessionToken -Session $session
            $body = Get-RequestBodyObject -Request $req
            $appId = [string]$body.applicationId
            if ([string]::IsNullOrWhiteSpace($appId)) { throw 'applicationId is required' }
            $displayName = Get-SecretDisplayName
            $payload = @{
                passwordCredential = @{
                    displayName = $displayName
                    endDateTime = (Get-Date).ToUniversalTime().AddYears(1).ToString('o')
                }
            }
            $result = Invoke-GraphJson -Token $token -Method Post -Uri "https://graph.microsoft.com/v1.0/applications/$appId/addPassword" -Body $payload
            Write-JsonResponse -Response $res -Body @{
                ok          = $true
                displayName = $displayName
                secretText  = $result.secretText
                keyId       = $result.keyId
                endDateTime = $result.endDateTime
            }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/secrets/delete-expired') {
            $token = Ensure-SessionToken -Session $session
            $body = Get-RequestBodyObject -Request $req
            $appId = [string]$body.applicationId
            if ([string]::IsNullOrWhiteSpace($appId)) { throw 'applicationId is required' }
            $app = Invoke-GraphGet -Token $token -Uri "https://graph.microsoft.com/v1.0/applications/$appId`?`$select=id,displayName,passwordCredentials"
            $now = [datetime]::UtcNow
            $expired = @($app.passwordCredentials) | Where-Object { $_.endDateTime -and ([datetime]$_.endDateTime) -lt $now } | Sort-Object { [datetime]$_.endDateTime }
            if (-not $expired -or $expired.Count -eq 0) { throw 'No expired secrets found for this application.' }
            $oldest = $expired[0]
            $payload = @{ keyId = $oldest.keyId }
            Invoke-GraphJson -Token $token -Method Post -Uri "https://graph.microsoft.com/v1.0/applications/$appId/removePassword" -Body $payload | Out-Null
            Write-JsonResponse -Response $res -Body @{
                ok          = $true
                keyId       = $oldest.keyId
                endDateTime = $oldest.endDateTime
            }
            return
        }

        if ($method -eq 'POST' -and $path -eq '/api/atr/add') {
            $token = Ensure-SessionToken -Session $session
            $body = Get-RequestBodyObject -Request $req
            $appObjectId = [string]$body.applicationId
            if ([string]::IsNullOrWhiteSpace($appObjectId)) { throw 'applicationId is required' }
            $perms = @(Get-BarracudaAtrPermissions)
            $msGraphAppId = '00000003-0000-0000-c000-000000000000'
            $app = Invoke-GraphGet -Token $token -Uri "https://graph.microsoft.com/v1.0/applications/$appObjectId`?`$select=id,appId,displayName,requiredResourceAccess"
            $existingRra = @($app.requiredResourceAccess)
            $msGraphEntry = $existingRra | Where-Object { $_.resourceAppId -eq $msGraphAppId } | Select-Object -First 1
            $existingAccess = @()
            if ($msGraphEntry -and $msGraphEntry.resourceAccess) { $existingAccess = @($msGraphEntry.resourceAccess) }
            $existingIds = @($existingAccess | ForEach-Object { $_.id })
            $barracudaIds = @($perms | ForEach-Object { $_.Id })
            $toAdd = @($perms | Where-Object { $existingIds -notcontains $_.Id })
            $toFix = @($existingAccess | Where-Object { $barracudaIds -contains $_.id -and $_.type -eq 'Scope' })

            if ($toAdd.Count -gt 0 -or $toFix.Count -gt 0) {
                $newAccess = [System.Collections.Generic.List[object]]::new()
                foreach ($ra in $existingAccess) {
                    $ptype = $ra.type
                    if ($barracudaIds -contains $ra.id) { $ptype = 'Role' }
                    $newAccess.Add(@{ id = $ra.id; type = $ptype })
                }
                foreach ($p in $toAdd) {
                    $newAccess.Add(@{ id = $p.Id; type = 'Role' })
                }
                $merged = [System.Collections.Generic.List[object]]::new()
                foreach ($rra in $existingRra) {
                    if ($rra.resourceAppId -eq $msGraphAppId) { continue }
                    $merged.Add($rra)
                }
                $merged.Add(@{
                    resourceAppId  = $msGraphAppId
                    resourceAccess = @($newAccess)
                })
                Invoke-GraphJson -Token $token -Method Patch -Uri "https://graph.microsoft.com/v1.0/applications/$appObjectId" -Body @{
                    requiredResourceAccess = @($merged)
                } | Out-Null
            }

            $consentGranted = [System.Collections.Generic.List[string]]::new()
            $consentFailed = [System.Collections.Generic.List[string]]::new()
            $appClientId = [string]$app.appId
            $clientSp = $null
            try {
                $spPage = Invoke-GraphGet -Token $token -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$appClientId'"
                if ($spPage.value -and $spPage.value.Count -gt 0) { $clientSp = $spPage.value[0] }
            } catch { }
            $msGraphSp = $null
            try {
                $gPage = Invoke-GraphGet -Token $token -Uri "https://graph.microsoft.com/v1.0/servicePrincipals?`$filter=appId eq '$msGraphAppId'"
                if ($gPage.value -and $gPage.value.Count -gt 0) { $msGraphSp = $gPage.value[0] }
            } catch { }

            if ($clientSp -and $msGraphSp) {
                $existingAssign = @()
                try {
                    $asg = Get-GraphPaged -Token $token -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($clientSp.id)/appRoleAssignments"
                    $existingAssign = @($asg | ForEach-Object { $_.appRoleId })
                } catch { }
                foreach ($p in $perms) {
                    if ($existingAssign -contains $p.Id) {
                        $consentGranted.Add("$($p.Name) (already consented)")
                        continue
                    }
                    try {
                        Invoke-GraphJson -Token $token -Method Post -Uri "https://graph.microsoft.com/v1.0/servicePrincipals/$($clientSp.id)/appRoleAssignments" -Body @{
                            principalId = $clientSp.id
                            resourceId  = $msGraphSp.id
                            appRoleId   = $p.Id
                        } | Out-Null
                        $consentGranted.Add($p.Name)
                    } catch {
                        $consentFailed.Add("$($p.Name): $($_.Exception.Message)")
                    }
                }
            } else {
                $consentFailed.Add('Service principal not found; grant admin consent in Entra portal.')
            }

            Write-JsonResponse -Response $res -Body @{
                ok             = $true
                appName        = $app.displayName
                permissionsAdded = @($toAdd | ForEach-Object { $_.Name })
                consentGranted = @($consentGranted)
                consentFailed  = @($consentFailed)
            }
            return
        }

        Write-JsonResponse -Response $res -Body @{ error = "Not found: $method $path" } -StatusCode 404
        } finally {
            [System.Threading.Monitor]::Exit($session.Gate)
        }
    } catch {
        $msg = $_.Exception.Message
        Write-JsonResponse -Response $res -Body @{ error = $msg } -StatusCode 400
    }
}

# --- Listen ---
$script:MaxConcurrency = 8
if ($env:ESR_MAX_CONCURRENCY -match '^\d+$') {
    $script:MaxConcurrency = [Math]::Max(2, [int]$env:ESR_MAX_CONCURRENCY)
}

$script:RequestWorker = {
    param(
        $Context,
        $Sessions,
        $SessionCreateGate,
        $RunnerRoot,
        $PublicUrl,
        $AddRevokeSessions,
        $SecretDisplayNameTemplate,
        $XdrTokenCache,
        $XdrGate
    )
    $ErrorActionPreference = 'Stop'
    $script:Sessions = $Sessions
    $script:SessionCreateGate = $SessionCreateGate
    $script:RunnerRoot = $RunnerRoot
    $script:PublicUrl = $PublicUrl
    $script:AddRevokeSessions = [bool]$AddRevokeSessions
    $script:SecretDisplayNameTemplate = $SecretDisplayNameTemplate
    $script:XdrTokenCache = $XdrTokenCache
    $script:XdrGate = $XdrGate
    try {
        Handle-Api -Context $Context
    } catch {
        try {
            Write-JsonResponse -Response $Context.Response -Body @{ error = $_.Exception.Message } -StatusCode 500
        } catch { }
    }
}

$iss = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
$workerFunctions = @(
    'Get-LabPeopleUrl', 'Get-VScanMagicRosterUrl', 'Get-LabUsers', 'Get-LabUser', 'Save-LabUser', 'Remove-LabUser',
    'Write-JsonResponse', 'Write-BytesResponse', 'Get-RequestBodyObject', 'Get-SessionId', 'Get-OrCreateSession',
    'Invoke-GraphGet', 'Invoke-GraphJson', 'Get-GraphPaged', 'Ensure-SessionToken', 'Get-SecretDisplayName',
    'Get-BarracudaAtrPermissions', 'Handle-Api',
    'Get-XdrListPath', 'Get-XdrField', 'ConvertTo-XdrRecord', 'Get-XdrSeedLines', 'Initialize-XdrSeed',
    'Get-XdrClients', 'Save-XdrClients', 'Get-XdrMatchKey', 'Test-XdrWordMatch', 'Get-XdrCompactKey', 'Get-XdrKeyScore',
    'Get-XdrTenants', 'Find-XdrTenantMatch', 'Get-XdrAppScore', 'ConvertTo-XdrUtcString', 'Get-XdrSecretSummary',
    'Get-XdrTenantToken', 'Get-XdrTenantApps', 'Resolve-XdrApplication', 'Set-XdrClientAppFromGraph', 'Invoke-XdrAppMatch',
    'Get-XdrApplicationPasswords', 'Remove-XdrApplicationPassword', 'Get-XdrPasswordSortTime', 'Invoke-XdrSecretRotation',
    'Get-XdrImportNames', 'Copy-XdrAppFromSibling', 'Update-XdrStoredClient', 'Handle-XdrApi',
    'Get-EsrXoaRoot', 'Get-EsrGraphAppJobPath', 'Read-EsrGraphAppJob', 'Write-EsrGraphAppJob',
    'Test-EsrProcessRunning', 'Get-EsrGraphAppJobView', 'Start-EsrGraphAppSignIn', 'Stop-EsrGraphAppSignIn'
)
foreach ($name in $workerFunctions) {
    $fn = Get-Item -LiteralPath "function:$name"
    $iss.Commands.Add([System.Management.Automation.Runspaces.SessionStateFunctionEntry]::new($name, $fn.ScriptBlock.ToString()))
}
$iss.ImportPSModule(@($graphCredModule))
$script:Pool = [runspacefactory]::CreateRunspacePool(2, $script:MaxConcurrency, $iss, $Host)
$script:Pool.Open()

if (-not ('EsrInvoke' -as [type])) {
    Add-Type -ReferencedAssemblies ([powershell].Assembly.Location) -TypeDefinition @'
using System;
using System.Management.Automation;
public static class EsrInvoke {
    public static void Start(PowerShell ps) {
        ps.BeginInvoke<PSObject>(null, new PSInvocationSettings(), delegate (IAsyncResult ar) {
            try { ps.EndInvoke(ar); }
            catch (Exception) { }
            finally { try { ps.Dispose(); } catch (Exception) { } }
        }, null);
    }
}
'@
}

$prefix = if ($script:ListenLab) { "http://+:$Port/" } else { "http://127.0.0.1:$Port/" }
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add($prefix)
try {
    $listener.Start()
} catch {
    throw "Failed to bind $prefix. On Linux lab, use -ListenLab and ensure nothing else owns port $Port. $_"
}

Write-Host "Entra Secret Rotate web runner listening on $prefix"
Write-Host "Public URL: $script:PublicUrl"
Write-Host "GraphAppCredential: $graphCredModule"
Write-Host "EOA_CREDENTIAL_STORE=$([string]$env:EOA_CREDENTIAL_STORE)"
Write-Host "Parallel workers: $($script:MaxConcurrency)"

if (-not $NoBrowser -and -not $script:ListenLab) {
    try { Start-Process $script:PublicUrl } catch { }
}

$pendingAccept = $null
while (-not $script:ShutdownRequested) {
    $context = $null
    try {
        if (-not $pendingAccept) {
            $pendingAccept = $listener.BeginGetContext($null, $null)
        }
        if (-not $pendingAccept.AsyncWaitHandle.WaitOne(500)) { continue }
        if ($script:ShutdownRequested) { break }
        $context = $listener.EndGetContext($pendingAccept)
        $pendingAccept = $null
        $ps = [powershell]::Create()
        $ps.RunspacePool = $script:Pool
        [void]$ps.AddScript($script:RequestWorker.ToString()).
            AddArgument($context).
            AddArgument($script:Sessions).
            AddArgument($script:SessionCreateGate).
            AddArgument($script:RunnerRoot).
            AddArgument($script:PublicUrl).
            AddArgument($script:AddRevokeSessions).
            AddArgument($script:SecretDisplayNameTemplate).
            AddArgument($script:XdrTokenCache).
            AddArgument($script:XdrGate)
        [EsrInvoke]::Start($ps)
    } catch {
        if ($script:ShutdownRequested) { break }
        Write-Warning "Request error: $($_.Exception.Message)"
        if ($context) {
            try { Write-JsonResponse -Response $context.Response -Body @{ error = $_.Exception.Message } -StatusCode 500 } catch { }
        }
    }
}

try { $listener.Stop() } catch { }
try { $listener.Close() } catch { }
try { $script:Pool.Close() } catch { }
try { $script:Pool.Dispose() } catch { }
Write-Host 'Stopped.'
