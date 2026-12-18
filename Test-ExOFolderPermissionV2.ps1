<#
.SYNOPSIS
    Probe (test tenant only): can folderPermission move from the beta InvokeCommand endpoint to the v2.0
    MailboxFolderPermission endpoint? The question is whether the calendar can be addressed as '<oid>:\Calendar'
    when the folder is localized (e.g. 'Agenda'), so Get-MailboxFolderStatistics (beta only) is not needed.

    Uses the first user from testinput.json. Writes results\<timestamp>_FolderPermissionV2\probe.log.
      1. beta Get-MailboxFolderStatistics: actual calendar folder name (reference)
      2. v2.0 and beta Get-MailboxFolderPermission with ':\Calendar' and ':\<actual name>'
      3. v2.0 Set-MailboxFolderPermission for Default via every identity that worked in step 2: change to a different
         access right, check, and set the original right back (always, also on errors)
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),
    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json'),
    [int]$UserIndex = 0
)

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_FolderPermissionV2"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'probe.log'
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $line
}

$text = (Get-Content -LiteralPath $ActionContextPath -Raw).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$configuration = ($text | ConvertFrom-Json).Configuration
$ActionContext = [pscustomobject]@{ Configuration = $configuration }
$connectorScript = Join-Path $RepoPath 'permissions\folderPermission\grantPermission.ps1'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($connectorScript, [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
$script:token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'
$tenant = $configuration.TenantID
$user = @((Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json).Users)[$UserIndex]
$userId = "$($user.Id)".Trim()
Write-Log "Tenant $tenant | test user $($user.Name) ($userId)" 'Cyan'

function Invoke-ExO {
    # Returns @{ Ok; Status; Value; Error } instead of throwing, so every variant is logged
    param([ValidateSet('beta', 'v2.0')][string]$Endpoint, [string]$CmdletName, [hashtable]$Parameters)
    $path = if ($Endpoint -eq 'v2.0') { 'MailboxFolderPermission' } else { 'InvokeCommand' }
    $cmdletParameters = if ($Endpoint -eq 'beta') { @{ ErrorAction = 'Stop' } + $Parameters } else { $Parameters }
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $cmdletParameters } } | ConvertTo-Json -Depth 10 -Compress
    $headers = @{
        Authorization       = "Bearer $script:token"
        Accept              = 'application/json'
        'X-AnchorMailbox'   = "Oid:$userId@$tenant"
        'client-request-id' = [guid]::NewGuid().ToString()
    }
    try {
        $response = Invoke-WebRequest -Uri "https://outlook.office365.com/adminapi/$Endpoint/$tenant/$path" -Method Post -Headers $headers `
            -ContentType 'application/json; charset=utf-8' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60 -UseBasicParsing
        $json = if ($response.Content) { $response.Content | ConvertFrom-Json } else { $null }
        if ($json.'@adminapi.errors') {
            return [pscustomobject]@{ Ok = $false; Status = [int]$response.StatusCode; Value = $null; Error = ($json.'@adminapi.errors' | ConvertTo-Json -Depth 5 -Compress) }
        }
        $warnings = if ($json.'@adminapi.warnings') { " warnings: $($json.'@adminapi.warnings' -join ' | ')" } else { '' }
        [pscustomobject]@{ Ok = $true; Status = [int]$response.StatusCode; Value = @($json.value | Where-Object { $null -ne $_ }); Error = $warnings }
    }
    catch {
        $status = try { [int]$_.Exception.Response.StatusCode } catch { 0 }
        $detail = if ($_.ErrorDetails.Message) { $_.ErrorDetails.Message } else { $_.Exception.Message }
        [pscustomobject]@{ Ok = $false; Status = $status; Value = $null; Error = (($detail -replace '\s+', ' ').Substring(0, [Math]::Min(400, ($detail -replace '\s+', ' ').Length))) }
    }
}
function Format-Rights($Result) {
    @($Result.Value | ForEach-Object { $u = if ($_.User.DisplayName) { $_.User.DisplayName } else { "$($_.User)" }; "$u=$(@($_.AccessRights) -join ',')" }) -join '; '
}
function Get-DefaultRights([string]$Identity) {
    $r = Invoke-ExO -Endpoint 'v2.0' -CmdletName 'Get-MailboxFolderPermission' -Parameters @{ Identity = $Identity; User = 'Default' }
    if (-not $r.Ok) { $r = Invoke-ExO -Endpoint 'v2.0' -CmdletName 'Get-MailboxFolderPermission' -Parameters @{ Identity = $Identity } }
    $entry = @($r.Value) | Where-Object { "$($_.User)" -match 'Default|Standaard' -or "$($_.User.DisplayName)" -match 'Default|Standaard' } | Select-Object -First 1
    if (-not $entry -and @($r.Value).Count -eq 1) { $entry = $r.Value[0] }
    @($entry.AccessRights) -join ','
}

#region 1. Actual calendar folder name (beta)
$stats = Invoke-ExO -Endpoint 'beta' -CmdletName 'Get-MailboxFolderStatistics' -Parameters @{ Identity = $userId; FolderScope = 'Calendar' }
$calendar = @($stats.Value) | Where-Object { $_.FolderType -eq 'Calendar' } | Select-Object -First 1
if (-not $calendar) { Write-Log "FATAL: calendar folder not found via beta ($($stats.Status) $($stats.Error))" 'Red'; return }
Write-Log "Reference: calendar folder is [$($calendar.Name)] (FolderPath $($calendar.FolderPath))" 'Cyan'
if ($calendar.Name -eq 'Calendar') { Write-Log 'NOTE: the folder is not localized now, so this run cannot show whether :\Calendar works for a localized folder. Run it while the folder is called Agenda (before task 12a).' 'Yellow' }
#endregion

#region 2. Get-MailboxFolderPermission variants
$identities = [ordered]@{ 'Calendar' = "$($userId):\Calendar" }
if ($calendar.Name -ne 'Calendar') { $identities[$calendar.Name] = "$($userId):\$($calendar.Name)" }
$working = [System.Collections.Generic.List[string]]::new()
foreach ($endpoint in 'v2.0', 'beta') {
    foreach ($name in $identities.Keys) {
        $r = Invoke-ExO -Endpoint $endpoint -CmdletName 'Get-MailboxFolderPermission' -Parameters @{ Identity = $identities[$name] }
        $color = if ($r.Ok) { 'Green' } else { 'Red' }
        Write-Log ("{0,-4} {1,-5} Get-MailboxFolderPermission :\{2,-10} HTTP {3} | {4}{5}" -f $(if ($r.Ok) { 'OK' } else { 'FAIL' }), $endpoint, $name, $r.Status, $(if ($r.Ok) { Format-Rights $r } else { '' }), $r.Error) $color
        if ($r.Ok -and $endpoint -eq 'v2.0') { $working.Add($name) }
    }
}
#endregion

#region 3. v2.0 Set-MailboxFolderPermission via each working identity, then restore
foreach ($name in $working) {
    $identity = $identities[$name]
    $original = Get-DefaultRights $identity
    if (-not $original) { Write-Log "SKIP Set via :\$($name): Default entry not found" 'Yellow'; continue }
    $target = if ($original -eq 'LimitedDetails') { 'Reviewer' } else { 'LimitedDetails' }
    try {
        $set = Invoke-ExO -Endpoint 'v2.0' -CmdletName 'Set-MailboxFolderPermission' -Parameters @{ Identity = $identity; User = 'Default'; AccessRights = @($target) }
        $after = Get-DefaultRights "$($userId):\$($calendar.Name)"
        $ok = $set.Ok -and $after -eq $target
        Write-Log ("{0} v2.0  Set-MailboxFolderPermission :\{1} Default {2} -> {3}: HTTP {4}, now [{5}] {6}" -f $(if ($ok) { 'OK  ' } else { 'FAIL' }), $name, $original, $target, $set.Status, $after, $set.Error) $(if ($ok) { 'Green' } else { 'Red' })
    }
    finally {
        $back = Invoke-ExO -Endpoint 'v2.0' -CmdletName 'Set-MailboxFolderPermission' -Parameters @{ Identity = "$($userId):\$($calendar.Name)"; User = 'Default'; AccessRights = @($original -split ',') }
        $now = Get-DefaultRights "$($userId):\$($calendar.Name)"
        Write-Log ("{0} restore Default to [{1}]: HTTP {2}, now [{3}] {4}" -f $(if ($now -eq $original) { 'OK  ' } else { 'FAIL' }), $original, $back.Status, $now, $back.Error) $(if ($now -eq $original) { 'Green' } else { 'Red' })
    }
}
#endregion

$verdict = if ($calendar.Name -eq 'Calendar') { 'not conclusive (folder not localized)' }
elseif ($working -contains 'Calendar') { 'YES: v2.0 accepts :\Calendar for a localized calendar, folderPermission can move to v2.0 without Get-MailboxFolderStatistics' }
else { 'NO: v2.0 needs the localized folder name, folderPermission stays on beta' }
Write-Log "Conclusion: $verdict" 'Cyan'
Write-Log "Log: $logPath"
