<#
.SYNOPSIS
    Read-only probe before the routing tests (changes nothing in the tenant):
      1. Does X-AnchorMailbox 'Oid:<shared mailbox id>@<tenant id>' work, and to which backend server (X-CalculatedBETarget)
         does Exchange route with the System anchor, the Mailbox anchor and with X-PreferServerAffinity?
      2. Does the -DomainController parameter exist in Exchange Online (Get-RecipientPermission)?
      3. OriginatingServer (domain controller) of the shared mailbox, as reported by Get-Mailbox.
    Output: console and results\<timestamp>_Routing\routing.log
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),
    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json'),
    [int]$Repeat = 3
)

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_Routing"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'routing.log'
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $line
}
trap {
    Write-Log "FATAL: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    break
}

# Configuration from the HelloID preview output, wrapped in ( ... )
$text = (Get-Content -LiteralPath $ActionContextPath -Raw).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$configuration = ($text | ConvertFrom-Json).Configuration
$ActionContext = [pscustomobject]@{ Configuration = $configuration }

# Certificate and token functions from the connector script, so authentication is identical
$connectorScript = Join-Path $RepoPath 'permissions\sharedMailboxes\grantPermission.ps1'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($connectorScript, [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
$token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'

$mailbox = @((Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json).SharedMailboxes)[0]
$tenant = $configuration.TenantID
$anchors = [ordered]@{
    'System'            = @{ 'X-AnchorMailbox' = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$tenant" }
    'Mailbox'           = @{ 'X-AnchorMailbox' = "Oid:$($mailbox.Id)@$tenant" }
    'System + affinity' = @{ 'X-AnchorMailbox' = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$tenant"; 'X-PreferServerAffinity' = 'true' }
    'Mailbox + affinity' = @{ 'X-AnchorMailbox' = "Oid:$($mailbox.Id)@$tenant"; 'X-PreferServerAffinity' = 'true' }
}

function Invoke-Probe {
    param([hashtable]$ExtraHeaders, [string]$CmdletName, [hashtable]$Parameters, [string]$Select)
    $headers = @{ Authorization = "Bearer $token"; Accept = 'application/json'; 'client-request-id' = [guid]::NewGuid().ToString() } + $ExtraHeaders
    $uri = "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand$(if ($Select) { "?`$select=$Select" })"
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $Parameters } } | ConvertTo-Json -Depth 5 -Compress
    $responseHeaders = $null
    try {
        $response = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60 -ResponseHeadersVariable 'responseHeaders'
        $errorText = "$($response.'@adminapi.errors')"
        [pscustomobject]@{ Status = 200; Error = $errorText; Value = @($response.value); BE = "$($responseHeaders['X-CalculatedBETarget'])"; FE = "$($responseHeaders['X-FEServer'])" }
    }
    catch {
        $status = if ($_.Exception.Response) { [int]$_.Exception.Response.StatusCode } else { $null }
        # Only the first line: an unreadable (compressed) error body gives a long .NET stack trace
        $errorText = ("$($_.Exception.Message) $($_.ErrorDetails.Message)" -split "`r?`n")[0]
        [pscustomobject]@{ Status = $status; Error = $errorText; Value = @(); BE = ''; FE = '' }
    }
}

Write-Log "Shared mailbox for the probe: $($mailbox.Name) ($($mailbox.Id))" 'Cyan'

Write-Log '1. Routing per anchor (Get-RecipientPermission, read-only)' 'Cyan'
foreach ($name in $anchors.Keys) {
    for ($i = 1; $i -le $Repeat; $i++) {
        $result = Invoke-Probe -ExtraHeaders $anchors[$name] -CmdletName 'Get-RecipientPermission' -Parameters @{ Identity = $mailbox.Id; ErrorAction = 'Stop' } -Select 'Trustee'
        $color = if ($result.Status -eq 200 -and -not $result.Error) { 'Green' } else { 'Red' }
        Write-Log ("   {0,-20} #{1} status={2} BE={3} FE={4} {5}" -f $name, $i, $result.Status, $result.BE, $result.FE, $result.Error) $color
    }
}

Write-Log '2. Does -DomainController exist? (Get-RecipientPermission -DomainController, read-only)' 'Cyan'
$result = Invoke-Probe -ExtraHeaders $anchors['System'] -CmdletName 'Get-RecipientPermission' -Parameters @{ Identity = $mailbox.Id; DomainController = 'probe.invalid'; ErrorAction = 'Stop' } -Select 'Trustee'
Write-Log "   status=$($result.Status) error=$($result.Error)"
Write-Log '   (an error about an unknown parameter, or 403 Forbidden, means: not usable in Exchange Online)'

Write-Log '3. OriginatingServer of the shared mailbox (Get-Mailbox, read-only)' 'Cyan'
for ($i = 1; $i -le $Repeat; $i++) {
    $result = Invoke-Probe -ExtraHeaders $anchors['System'] -CmdletName 'Get-Mailbox' -Parameters @{ Identity = $mailbox.Id; ErrorAction = 'Stop' } -Select 'OriginatingServer,ServerName,Database'
    $value = $result.Value | Select-Object -First 1
    Write-Log "   #$i status=$($result.Status) OriginatingServer=$($value.OriginatingServer) ServerName=$($value.ServerName) Database=$($value.Database) BE=$($result.BE) $($result.Error)"
}
Remove-Variable token
Write-Log "Log: $logPath" 'Cyan'
