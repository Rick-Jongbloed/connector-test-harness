<#
.SYNOPSIS
    Creates shared mailboxes in the test tenant via the Exchange Admin API (beta InvokeCommand, New-Mailbox -Shared),
    without the ExchangeOnlineManagement module. Also an R&D test: New-Mailbox is not available on the v2.0 endpoints.

.DESCRIPTION
    Based on resources/sharedMailboxes/resources.ps1 of HelloID-Conn-Prov-Target-ExchangeOnline (New-Mailbox -Shared with
    Name, DisplayName and PrimarySmtpAddress). Authentication and configuration are the same as the connector: the
    certificate functions are taken from the connector script, the Configuration from actionContext.json.
    Existing mailboxes (same alias) are skipped. With -AddToTestInput the mailboxes are added to testinput.json.

.EXAMPLE
    pwsh .\New-TestSharedMailboxes.ps1 -Count 3 -AddToTestInput
#>
[CmdletBinding()]
param(
    [int]$Count = 3,

    # Name prefix; the mailboxes get the names <Prefix> 1 .. <Prefix> <Count>
    [string]$NamePrefix = 'smb_LiveTest',

    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',

    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),

    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json'),

    [switch]$AddToTestInput
)

$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_NewSharedMailboxes"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'newsharedmailboxes.log'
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

# Certificate and token functions: take them from the connector script, so authentication is identical
$connectorScript = Join-Path $RepoPath 'permissions\sharedMailboxes\grantPermission.ps1'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($connectorScript, [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }

$token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'
$headers = @{
    Authorization     = "Bearer $token"
    Accept            = 'application/json'
    'X-AnchorMailbox' = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$($configuration.TenantID)"
}
Remove-Variable token

function Invoke-ExOCmdlet {
    param([string]$Endpoint, [string]$CmdletName, [hashtable]$Parameters, [string]$Select)
    $uri = "https://outlook.office365.com/adminapi/$Endpoint/$($configuration.TenantID)/$(if ($Endpoint -eq 'beta') { 'InvokeCommand' } else { 'Mailbox' })"
    if ($Select) { $uri = "$($uri)?`$select=$Select" }
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $Parameters } } | ConvertTo-Json -Depth 10 -Compress
    $requestHeaders = $headers.Clone()
    $requestHeaders['client-request-id'] = [guid]::NewGuid().ToString()
    $response = Invoke-RestMethod -Uri $uri -Method Post -Headers $requestHeaders -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60
    foreach ($warning in @($response.'@adminapi.warnings')) { if ($warning) { Write-Log "WARNING: $($CmdletName): $warning" 'Yellow' } }
    if ($response.'@adminapi.errors') { throw "$CmdletName failed (client-request-id $($requestHeaders['client-request-id'])): $($response.'@adminapi.errors' -join ' | ')" }
    @($response.value)
}

function Get-SharedMailboxByAlias {
    param([string]$Alias)
    # v2.0 Get-Mailbox supports Identity; a non-existing identity returns an error
    try {
        Invoke-ExOCmdlet -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ Identity = $Alias } -Select 'ExternalDirectoryObjectId,DisplayName,PrimarySmtpAddress,RecipientTypeDetails'
    }
    catch {
        if ("$($_.Exception.Message) $($_.ErrorDetails.Message)" -match "couldn't be found|ManagementObjectNotFound|not found") { return $null }
        throw
    }
}

$domain = $configuration.Organization
if ([string]::IsNullOrEmpty($domain)) { throw 'Configuration.Organization is empty; needed for the e-mail address' }

$created = [System.Collections.Generic.List[object]]::new()
for ($i = 1; $i -le $Count; $i++) {
    $name = "$NamePrefix $i"
    $alias = ($name -replace '[^A-Za-z0-9]', '').ToLower()
    $smtp = "$alias@$domain"

    $existing = Get-SharedMailboxByAlias -Alias $alias
    if ($existing) {
        Write-Log "Exists already: $name ($smtp) id $(@($existing)[0].ExternalDirectoryObjectId)"
        $created.Add([pscustomobject]@{ Name = $name; Id = @($existing)[0].ExternalDirectoryObjectId })
        continue
    }

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    [void](Invoke-ExOCmdlet -Endpoint 'beta' -CmdletName 'New-Mailbox' -Parameters @{
            Shared             = $true
            Name               = $name
            DisplayName        = $name
            Alias              = $alias
            PrimarySmtpAddress = $smtp
            ErrorAction        = 'Stop'
        })
    Write-Log "Created via beta New-Mailbox: $name ($smtp) in $([math]::Round($stopwatch.Elapsed.TotalSeconds, 1)) s"

    # The ExternalDirectoryObjectId is filled after the sync to Entra ID; wait for it (max. 2 minutes)
    $id = $null
    for ($attempt = 1; $attempt -le 24 -and -not $id; $attempt++) {
        Start-Sleep -Seconds 5
        $mailbox = Get-SharedMailboxByAlias -Alias $alias
        if ($mailbox -and @($mailbox)[0].ExternalDirectoryObjectId) { $id = @($mailbox)[0].ExternalDirectoryObjectId }
    }
    if (-not $id) {
        Write-Log "WARNING: $name was created, but no ExternalDirectoryObjectId yet. Run Discover later." 'Yellow'
        continue
    }
    Write-Log "    ExternalDirectoryObjectId $id (after $([math]::Round($stopwatch.Elapsed.TotalSeconds, 1)) s)"
    $created.Add([pscustomobject]@{ Name = $name; Id = $id })
}

if ($AddToTestInput -and $created.Count -gt 0) {
    $testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
    $mailboxes = [System.Collections.Generic.List[object]]::new()
    @($testInput.SharedMailboxes) | ForEach-Object { $mailboxes.Add($_) }
    foreach ($mailbox in $created) {
        if ($mailbox.Id -notin $mailboxes.Id) { $mailboxes.Add($mailbox) }
    }
    $testInput.SharedMailboxes = $mailboxes
    $testInput | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $TestInputPath -Encoding utf8
    Write-Log "testinput.json now has $($mailboxes.Count) shared mailboxes"
}
