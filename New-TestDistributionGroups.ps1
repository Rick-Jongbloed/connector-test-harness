<#
.SYNOPSIS
    Creates distribution groups (or mail-enabled security groups) in the test tenant via the Exchange Admin API
    (beta InvokeCommand, New-DistributionGroup), without the ExchangeOnlineManagement module.
    Also an R&D test: New-DistributionGroup is on the Confluence list as "not tested".

.DESCRIPTION
    Authentication and configuration are the same as the connector (certificate functions from the connector script,
    Configuration from actionContext.json). Existing groups (same alias) are skipped.
    With -AddToTestInput the groups are added to testinput.json.

.EXAMPLE
    pwsh .\New-TestDistributionGroups.ps1 -Count 8 -AddToTestInput
    pwsh .\New-TestDistributionGroups.ps1 -Count 2 -Type Security -NamePrefix 'mesec_LiveTest' -AddToTestInput
#>
[CmdletBinding()]
param(
    [int]$Count = 3,

    # Name prefix; the groups get the names <Prefix> 1 .. <Prefix> <Count>
    [string]$NamePrefix = 'dl_LiveTest',

    # Distribution = distribution list, Security = mail-enabled security group
    [ValidateSet('Distribution', 'Security')]
    [string]$Type = 'Distribution',

    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',

    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),

    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json'),

    [switch]$AddToTestInput
)

$ErrorActionPreference = 'Stop'
$InformationPreference = 'Continue'

$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_NewDistributionGroups"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'newdistributiongroups.log'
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

function Get-GroupByAlias {
    param([string]$Alias)
    try {
        Invoke-ExOCmdlet -Endpoint 'beta' -CmdletName 'Get-DistributionGroup' -Parameters @{ Identity = $Alias; ErrorAction = 'Stop' } -Select 'Guid,DisplayName,PrimarySmtpAddress,RecipientTypeDetails'
    }
    catch {
        if ("$($_.Exception.Message) $($_.ErrorDetails.Message)" -match "couldn't be found|ManagementObjectNotFound|not found|NotFound") { return $null }
        throw
    }
}

$domain = $configuration.Organization
if ([string]::IsNullOrEmpty($domain)) { throw 'Configuration.Organization is empty; needed for the e-mail address' }

$displayPrefix = if ($Type -eq 'Security') { 'Mail-enabled Security Group' } else { 'Distribution Group' }
$created = [System.Collections.Generic.List[object]]::new()
for ($i = 1; $i -le $Count; $i++) {
    $name = "$NamePrefix $i"
    $alias = ($name -replace '[^A-Za-z0-9]', '').ToLower()
    $smtp = "$alias@$domain"

    $existing = Get-GroupByAlias -Alias $alias
    if ($existing) {
        Write-Log "Exists already: $name ($smtp) guid $(@($existing)[0].Guid)"
        $created.Add([pscustomobject]@{ Name = "$displayPrefix - $name"; Id = "$(@($existing)[0].Guid)" })
        continue
    }

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    [void](Invoke-ExOCmdlet -Endpoint 'beta' -CmdletName 'New-DistributionGroup' -Parameters @{
            Name               = $name
            DisplayName        = $name
            Alias              = $alias
            PrimarySmtpAddress = $smtp
            Type               = $Type
            ErrorAction        = 'Stop'
        })
    Write-Log "Created via beta New-DistributionGroup: $name ($smtp, $Type) in $([math]::Round($stopwatch.Elapsed.TotalSeconds, 1)) s"

    $guid = $null
    for ($attempt = 1; $attempt -le 24 -and -not $guid; $attempt++) {
        Start-Sleep -Seconds 5
        $group = Get-GroupByAlias -Alias $alias
        if ($group -and @($group)[0].Guid) { $guid = "$(@($group)[0].Guid)" }
    }
    if (-not $guid) {
        Write-Log "WARNING: $name was created, but cannot be retrieved yet. Run Discover later." 'Yellow'
        continue
    }
    Write-Log "    Guid $guid (after $([math]::Round($stopwatch.Elapsed.TotalSeconds, 1)) s)"
    $created.Add([pscustomobject]@{ Name = "$displayPrefix - $name"; Id = $guid })
}

if ($AddToTestInput -and $created.Count -gt 0) {
    $testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
    $groups = [System.Collections.Generic.List[object]]::new()
    @($testInput.Groups) | ForEach-Object { $groups.Add($_) }
    foreach ($group in $created) {
        if ($group.Id -notin $groups.Id) { $groups.Add($group) }
    }
    $testInput.Groups = $groups
    $testInput | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $TestInputPath -Encoding utf8
    Write-Log "testinput.json now has $($groups.Count) groups"
}
