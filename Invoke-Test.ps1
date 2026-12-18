<#
.SYNOPSIS
    Runs one connector permission script against a mocked Exchange Admin API (no tenant needed).
    Used by Invoke-MockSuite.ps1; can also be run on its own.
#>
param(
    [Parameter(Mandatory)][string]$Script,
    [Parameter(Mandatory)][string]$Permission,
    [hashtable]$Scenario = @{},
    [string]$PermissionDisplayName
)
$ErrorActionPreference = 'Continue'
# Information records are still captured by the 6>&1 redirect below; 'SilentlyContinue' prevents them from also being shown twice
$InformationPreference = 'SilentlyContinue'

# Self-signed certificate with private key, as HelloID would provide
$rsa = [System.Security.Cryptography.RSA]::Create(2048)
$req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=test', $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
$cert = $req.CreateSelfSigned([datetimeoffset]::Now.AddDays(-1), [datetimeoffset]::Now.AddDays(1))
$pfx = [Convert]::ToBase64String($cert.Export('Pfx', 'pw'))

$global:mock = @{
    Present        = [bool]$Scenario.InitiallyPresent
    ApplyDelay     = [int]$Scenario.VisibleAfterChecks   # number of Get-* calls before a change becomes visible
    PendingChecks  = 0
    Fail503        = [int]$Scenario.Fail503              # first N write calls return 503
    WriteErrorText = $Scenario.WriteErrorText            # cmdlet error (HTTP 200 @adminapi.errors) on write
    ConnError      = [int]$Scenario.ConnError            # first N write calls fail without HTTP response (connection error)
    NoCalendar     = [bool]$Scenario.NoCalendar
    IgnoreWrites   = [int]$Scenario.IgnoreWrites         # first N write calls report success but change nothing
    Calls          = [System.Collections.Generic.List[string]]::new()
}

function global:Invoke-RestMethod {
    param($Uri, $Method, $Headers, $ContentType, $Body, $TimeoutSec)
    $m = $global:mock
    if ($Uri -like '*login.microsoftonline.com*') { return @{ access_token = 'token' } }
    $json = [System.Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json
    $cmd = $json.CmdletInput.CmdletName
    $m.Calls.Add("$cmd identity=$($json.CmdletInput.Parameters.Identity) state=$($json.CmdletInput.Parameters.AutoReplyState)$($json.CmdletInput.Parameters.AccessRights)$($json.CmdletInput.Parameters.Language) member=$($json.CmdletInput.Parameters.Member) ea=$($json.CmdletInput.Parameters.ErrorAction) timeout=$TimeoutSec anchorOK=$($Headers['X-AnchorMailbox'] -eq $(if ($Script -like '*sharedMailboxes*') { 'Oid:mbx-oid@00000000-1111-2222-3333-444444444444' } elseif ($Script -match 'folderPermission|outOfOffice|regionalConfiguration') { 'Oid:user-oid@00000000-1111-2222-3333-444444444444' } else { 'APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@00000000-1111-2222-3333-444444444444' })) reqid=$([bool]$Headers['client-request-id'])")
    if ($cmd -eq 'Get-MailboxFolderStatistics') {
        if ($m.NoCalendar) { return @{ value = @() } }
        return @{ value = @(@{ Name = 'Agenda'; FolderType = 'Calendar' }, @{ Name = 'Verjaardagen'; FolderType = 'User Created' }) }
    }
    if ($cmd -like 'Get-*') {
        if ($m.PendingChecks -gt 0) { $m.PendingChecks--; $visible = -not $m.Present } else { $visible = $m.Present }
        if ($visible) { return @{ value = @(@{ User = 'u'; Trustee = 'u'; AccessRights = @('FullAccess', 'SendAs'); Deny = $false; IsInherited = $false; AccessControlType = 'Allow' }) } }
        return @{ value = @() }
    }
    if ($m.Fail503 -gt 0) {
        $m.Fail503--
        throw [Microsoft.PowerShell.Commands.HttpResponseException]::new('Service Unavailable', [System.Net.Http.HttpResponseMessage]::new(503))
    }
    if ($m.ConnError -gt 0) {
        $m.ConnError--
        throw [System.Net.Http.HttpRequestException]::new('An error occurred while sending the request.')
    }
    if ($m.WriteErrorText) { return @{ '@adminapi.errors' = @($m.WriteErrorText); value = @() } }
    if ($m.IgnoreWrites -gt 0) { $m.IgnoreWrites--; return @{ value = @() } }
    $target = $cmd -like 'Add-*' -or ($cmd -eq 'Set-Mailbox' -and $json.CmdletInput.Parameters.GrantSendOnBehalfTo.add)
    if ($m.Present -ne $target) { $m.Present = $target; $m.PendingChecks = $m.ApplyDelay }
    return @{ value = @() }
}
function global:Start-Sleep { param($Seconds, $Milliseconds) $global:mock.Calls.Add("sleep $Seconds$Milliseconds"); if ($Seconds) { Microsoft.PowerShell.Utility\Start-Sleep -Seconds $Seconds } else { Microsoft.PowerShell.Utility\Start-Sleep -Milliseconds $Milliseconds } }

$ActionContext = [pscustomobject]@{
    Configuration         = [pscustomobject]@{ TenantID = '00000000-1111-2222-3333-444444444444'; AppId = 'app'; AppCertificateBase64String = $pfx; AppCertificatePassword = 'pw'; OutOfOfficeReply = $Scenario.OutOfOfficeReply }
    References            = [pscustomobject]@{ Account = $(if ($Scenario.ContainsKey('AccountReference')) { $Scenario.AccountReference } else { 'user-oid' }); Permission = $(if ($Scenario.PermissionReference) { [pscustomobject]$Scenario.PermissionReference } else { [pscustomobject]@{ Id = 'mbx-oid'; Permission = $Permission } }) }
    DryRun                = [bool]$Scenario.DryRun
    PermissionDisplayName = $(if ($PermissionDisplayName) { $PermissionDisplayName } else { "Shared Mailbox - Test - $Permission" })
}
# Same shape as $outputContext in test/debugStart.ps1 of the HelloID V2 template
$OutputContext = [pscustomobject]@{
    Data              = $null
    PreviousData      = $null
    AuditLogs         = [System.Collections.Generic.List[object]]::new()
    AccountReference  = $null
    Success           = $null
    Permissions       = [System.Collections.Generic.List[object]]::new()
    AccountCorrelated = $false
}
$personContext = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'mocktest'; DisplayName = 'Mock test person' } }

. $Script 6>&1 3>&1 | ForEach-Object { "    > $_" }
"  calls ($($global:mock.Calls.Count)):"; $global:mock.Calls | Select-Object -First 4 | ForEach-Object { "    $_" }; if ($global:mock.Calls.Count -gt 4) { "    ... last: $($global:mock.Calls[-1])" }
"  RESULT Success=$($OutputContext.Success) | $($OutputContext.AuditLogs.Message)"
$global:lastMockResult = [pscustomobject]@{ Success = [bool]$OutputContext.Success; AuditLogs = @($OutputContext.AuditLogs.Message); Calls = @($global:mock.Calls) }
