# Runs one connector script against a mocked Microsoft Graph / Exchange Online and returns the outcome.
# $Routes: ordered list of @{ Method = 'GET'; Match = 'regex on uri'; Status = 200; Body = <object>; Times = n (optional) }
param(
    [Parameter(Mandatory)][string]$ScriptPath,
    [hashtable]$ActionContext = @{},
    [hashtable]$PersonContext = @{},
    [array]$Routes = @(),
    [hashtable]$Exo = @{}
)
$ErrorActionPreference = 'Continue'
$InformationPreference = 'SilentlyContinue'

$rsa = [System.Security.Cryptography.RSA]::Create(2048)
$req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=test', $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
$cert = $req.CreateSelfSigned([datetimeoffset]::Now.AddDays(-1), [datetimeoffset]::Now.AddDays(1))
$pfx = [Convert]::ToBase64String($cert.Export('Pfx', 'pw'))

$global:mockRoutes = @($Routes | ForEach-Object { $h = @{} + $_; if (-not $h.ContainsKey('Times')) { $h.Times = -1 }; $h })
$global:mockCalls = [System.Collections.Generic.List[string]]::new()
$global:mockExo = $Exo

function global:New-MockHttpError([int]$Status, $Body) {
    $exception = [Microsoft.PowerShell.Commands.HttpResponseException]::new("Response status code does not indicate success: $Status", [System.Net.Http.HttpResponseMessage]::new($Status))
    $record = [System.Management.Automation.ErrorRecord]::new($exception, 'WebCmdletWebResponseException', 'InvalidOperation', $null)
    if ($null -ne $Body) { $record.ErrorDetails = [System.Management.Automation.ErrorDetails]::new(($Body | ConvertTo-Json -Depth 10 -Compress)) }
    $record
}
function global:Invoke-RestMethod {
    param($Uri, $Method = 'GET', $Headers, $Body, $ContentType, [switch]$UseBasicParsing, $TimeoutSec, $ErrorAction, $Verbose)
    if ($Uri -like '*login.microsoftonline.com*') { return [pscustomobject]@{ access_token = 'tok' } }
    $bodyText = if ($Body -is [byte[]]) { [Text.Encoding]::UTF8.GetString($Body) } else { "$Body" }
    $global:mockCalls.Add("$($Method.ToUpper()) $Uri $bodyText")
    foreach ($r in $global:mockRoutes) {
        if ($r.Times -eq 0) { continue }
        if ($r.Method -and $r.Method -ne $Method.ToUpper()) { continue }
        if ("$Uri" -notmatch $r.Match) { continue }
        if ($r.Times -gt 0) { $r.Times-- }
        $status = if ($r.Status) { [int]$r.Status } else { 200 }
        if ($status -ge 400) { throw (New-MockHttpError -Status $status -Body $r.Body) }
        if ($null -eq $r.Body) { return $null }
        return ($r.Body | ConvertTo-Json -Depth 20 | ConvertFrom-Json)
    }
    throw (New-MockHttpError -Status 404 -Body @{ error = @{ code = 'NoRoute'; message = "no mock route for $Method $Uri" } })
}
function global:Connect-ManagedExchangeOnline { $global:mockCalls.Add('Connect-ManagedExchangeOnline') }
function global:Get-EXOMailbox { param($Filter, $Properties, $Identity) $global:mockCalls.Add("Get-EXOMailbox $Filter"); if ($global:mockExo.Mailbox) { [pscustomobject]$global:mockExo.Mailbox } }
function global:Set-Mailbox { $global:mockCalls.Add("Set-Mailbox $($args -join ' ')"); }

$actionContextObject = ([pscustomobject]@{
        Configuration            = [pscustomobject](@{ TenantID = 'tid'; AppId = 'app'; AppCertificateBase64String = $pfx; AppCertificatePassword = 'pw' } + $(if ($ActionContext.Configuration) { $ActionContext.Configuration } else { @{} }))
        DryRun                   = [bool]$ActionContext.DryRun
        Origin                   = $(if ($ActionContext.Origin) { $ActionContext.Origin } else { 'enforcement' })
        Operation                = $(if ($ActionContext.Operation) { $ActionContext.Operation } else { 'create' })
        PermissionDisplayName    = 'Test permission'
        References               = [pscustomobject]@{ Account = $(if ($ActionContext.ContainsKey('Account')) { $ActionContext.Account } else { 'user-1' }); ManagerAccount = $ActionContext.ManagerAccount; Permission = [pscustomobject]$ActionContext.Permission }
        Data                     = $(if ($ActionContext.Data) { $ActionContext.Data | ConvertTo-Json -Depth 10 | ConvertFrom-Json } else { [pscustomobject]@{} })
        CorrelationConfiguration = [pscustomobject]@{ Enabled = $true; AccountField = 'employeeId'; PersonFieldValue = $ActionContext.CorrelationValue }
    })
$outputContextObject = [pscustomobject]@{
    Data = $(if ($ActionContext.Data) { $ActionContext.Data | ConvertTo-Json -Depth 10 | ConvertFrom-Json } else { [pscustomobject]@{} })
    PreviousData = [pscustomobject]@{}; AuditLogs = [System.Collections.Generic.List[object]]::new(); AccountReference = $null
    Success = $false; Permissions = [System.Collections.Generic.List[object]]::new(); AccountCorrelated = $false; SubPermissions = [System.Collections.Generic.List[object]]::new()
}
$personContextObject = $PersonContext | ConvertTo-Json -Depth 10 | ConvertFrom-Json

# The script text runs inline with a marker at the end, as HelloID runs it inside its own wrapper: a return or exit at
# script level skips the marker (in HelloID it ends the run before $outputContext is read, so the action fails)
$stream = & {
    param($actionContext, $outputContext, $personContext, $__path)
    . ([scriptblock]::Create([System.IO.File]::ReadAllText($__path) + "`r`n'__SCRIPT_END__'"))
} $actionContextObject $outputContextObject $personContextObject $ScriptPath *>&1
$endedEarly = @($stream | Where-Object { $_ -is [string] -and $_ -eq '__SCRIPT_END__' }).Count -eq 0
$stream = @($stream | Where-Object { -not ($_ -is [string] -and $_ -eq '__SCRIPT_END__') })

[pscustomobject]@{
    # A script that does not reach its end has no result in HelloID: counted as failed
    Success  = [bool]$outputContextObject.Success -and -not $endedEarly
    EndedEarly = $endedEarly
    Audit    = @($outputContextObject.AuditLogs | ForEach-Object { "$(if ($_.IsError) { 'ERROR: ' })$($_.Message)" })
    Calls    = @($global:mockCalls)
    Warnings = @($stream | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { "$_" })
    Errors   = @($stream | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { "$_" })
    Output   = @($stream | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] -and $_ -isnot [System.Management.Automation.WarningRecord] -and $_ -isnot [System.Management.Automation.ErrorRecord] -and $_ -isnot [System.Management.Automation.VerboseRecord] -and $_ -isnot [System.Management.Automation.DebugRecord] -and $null -ne $_ })
    Data     = $outputContextObject.Data
    Info     = @($stream | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { "$($_.MessageData)" })
}
