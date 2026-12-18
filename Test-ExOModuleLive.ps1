<#
.SYNOPSIS
    Live test (Windows PowerShell 5.1, test tenant only, NO bulk) of the module-based ExchangeOnline connector
    (https://github.com/Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline), branch feature-exol-fixes-v4.
    The test creates its own distribution group and shared mailbox (with the connector resource scripts), runs the permission
    scripts on test users and removes everything it created at the end (also after an error).
      R  resources/groups and resources/sharedMailboxes: DryRun, real run, run again (correlate), and recovery of a half
         created object (created without attributes -> next run sets them via the e-mail address)
      G  permissions/groups: listing (reference = ExchangeObjectId), grant by ExchangeObjectId and by Guid, grant again,
         revoke, revoke again, import (chunk = own object: batch size patched to 1, no bulk), importSubPermissions
      S  permissions/sharedMailboxes: grant FullAccess + SendAs, grant again, revoke, revoke again, import,
         importSubPermissions (SendAs per mailbox on Guid), subPermission grant/update/revoke
      E  error text in the audit log is readable (no raw JSON)
    Per check: PASS / FAIL / INFO (INFO = observed Exchange behaviour for the record). Output:
    results\<timestamp>_ExOModule\exomodule.log and checks.csv
    The test users are Users[1] and Users[2] of testinput.json (existing accounts with a mailbox; they are only given and
    stripped of rights on the objects of this run).
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\HelloID-Conn-Prov-Target-ExchangeOnline',
    [string]$ActionContextPath = '',
    [string]$TestInputPath = ''
)
# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_ExOModule"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'exomodule.log'
$script:verdicts = New-Object System.Collections.Generic.List[object]
function Write-Log([string]$Message, [string]$Color = 'Gray') {
    $line = "{0:HH:mm:ss} {1}" -f (Get-Date), $Message
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $line -Encoding UTF8
}
function Write-Check([string]$Name, [bool]$Ok, [string]$Detail = '') {
    $script:verdicts.Add([pscustomobject]@{ Check = $Name; Result = $(if ($Ok) { 'PASS' } else { 'FAIL' }); Detail = $Detail })
    Write-Log ("{0} {1} | {2}" -f $(if ($Ok) { 'PASS' } else { 'FAIL' }), $Name, $Detail) $(if ($Ok) { 'Green' } else { 'Red' })
}
function Write-Info([string]$Name, [string]$Detail) {
    $script:verdicts.Add([pscustomobject]@{ Check = $Name; Result = 'INFO'; Detail = $Detail })
    Write-Log "INFO $Name | $Detail" 'Cyan'
}
function Get-FirstLine([string]$Text) { (("$Text") -split "`r?`n")[0] }

#region setup
$text = ([System.IO.File]::ReadAllText($ActionContextPath)).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$baseConfigJson = ($text | ConvertFrom-Json).Configuration | ConvertTo-Json -Depth 5
$configuration = $baseConfigJson | ConvertFrom-Json
foreach ($key in 'Organization', 'AppId', 'AppCertificateBase64String', 'AppCertificatePassword') {
    if ([string]::IsNullOrEmpty($configuration.$key)) { throw "Configuration key [$key] is missing in actionContext.json" }
}
$testInput = [System.IO.File]::ReadAllText($TestInputPath) | ConvertFrom-Json
$stamp = Get-Date -Format 'MMddHHmmss'
$tag = "exotest$stamp"
$departmentId = "T$stamp"                       # ExternalId of the test resource (CustomAttribute1)
$groupDisplayName = "$tag group"
$smbDisplayName = "$tag mailbox"
$org = $configuration.Organization
Write-Log "Repo: $RepoPath | PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition)) | tag $tag"
Write-Log "Branch: $(& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>&1) @ $(& git -C $RepoPath rev-parse --short HEAD 2>&1)"

Import-Module ExchangeOnlineManagement -Verbose:$false
$rawCert = [System.Convert]::FromBase64String($configuration.AppCertificateBase64String)
$script:certificate = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($rawCert, $configuration.AppCertificatePassword, [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable)
function Connect-TestExo {
    # The connector scripts disconnect at the end: reconnect (once) for the verification and cleanup of the test itself
    $connected = $false
    try { $connected = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object { $_.State -eq 'Connected' }).Count -gt 0 } catch { }
    if (-not $connected) {
        Connect-ExchangeOnline -Organization $configuration.Organization -AppId $configuration.AppId -Certificate $script:certificate -ShowBanner:$false -ShowProgress:$false -Verbose:$false
    }
}

function Invoke-ConnectorScript {
    param([string]$Path, [hashtable]$Context = @{}, [hashtable]$Patch = $null)
    $scriptPath = Join-Path $RepoPath $Path
    if ($Patch) {
        $content = [System.IO.File]::ReadAllText($scriptPath)
        foreach ($key in $Patch.Keys) {
            if (-not $content.Contains($key)) { throw "Patch text [$key] not found in $Path" }
            $content = $content.Replace($key, $Patch[$key])
        }
        $scriptPath = Join-Path $runFolder ("patched_" + ($Path -replace '[\\/]', '_'))
        [System.IO.File]::WriteAllText($scriptPath, $content, (New-Object System.Text.UTF8Encoding($true)))
    }
    $cfg = $baseConfigJson | ConvertFrom-Json
    $actionContext = [pscustomobject]@{
        Configuration         = $cfg
        DryRun                = [bool]$Context.DryRun
        Operation             = $(if ($Context.Operation) { $Context.Operation } else { 'grant' })
        PermissionDisplayName = $(if ($Context.PermissionDisplayName) { $Context.PermissionDisplayName } else { 'ExO module live test' })
        References            = [pscustomobject]@{ Account = $Context.Account; Permission = $(if ($Context.Permission) { [pscustomobject]$Context.Permission }) }
        CurrentPermissions    = @($Context.CurrentPermissions | Where-Object { $_ } | ForEach-Object { [pscustomobject]$_ })
        Data                  = [pscustomobject]@{}
    }
    $outputContext = [pscustomobject]@{
        AuditLogs = New-Object 'System.Collections.Generic.List[object]'; AccountReference = $null; Success = $false
        Permissions = New-Object 'System.Collections.Generic.List[object]'; SubPermissions = New-Object 'System.Collections.Generic.List[object]'
        Data = [pscustomobject]@{}
    }
    $contracts = @($Context.Contracts | Where-Object { $_ } | ForEach-Object { [pscustomobject]$_ })
    $personContext = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'exo-module-test'; Contracts = $contracts } }
    $resourceContext = [pscustomobject]@{ SourceData = @($Context.Resources | Where-Object { $_ } | ForEach-Object { [pscustomobject]$_ }) }
    $runner = @'
param($actionContext, $outputContext, $personContext, $resourceContext, $__path)
$InformationPreference = 'Continue'; $WarningPreference = 'Continue'; $ErrorActionPreference = 'Continue'
$PSCmdlet = $null
$__text = [System.IO.File]::ReadAllText($__path, [System.Text.Encoding]::UTF8)
& { . ([scriptblock]::Create($__text)) } *>&1
'__SCRIPT_END__'
'@
    $ps = [powershell]::Create('CurrentRunspace')
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $streamList = New-Object System.Collections.Generic.List[object]
    $step = 'invoke'
    try {
        $null = $ps.AddScript($runner, $true).AddArgument($actionContext).AddArgument($outputContext).AddArgument($personContext).AddArgument($resourceContext).AddArgument($scriptPath)
        $invokeResult = $ps.Invoke()
        $step = 'collect output'
        foreach ($o in $invokeResult) { $streamList.Add($o) }
        $step = 'collect errors'
        foreach ($o in $ps.Streams.Error) { $streamList.Add($o) }
    }
    catch { $streamList.Add([System.Management.Automation.ErrorRecord]::new($_.Exception.GetBaseException(), 'ScriptTerminated', 'NotSpecified', $null)) }
    finally { $ps.Dispose() }
    $sw.Stop()
    $ended = $false
    $filtered = New-Object System.Collections.Generic.List[object]
    $step = 'filter'
    foreach ($item in $streamList) {
        $isEnd = $false
        if ($null -ne $item) {
            try { if ($item.GetType().FullName -eq 'System.String') { $isEnd = [string]::Equals([string]$item, '__SCRIPT_END__') } } catch { $isEnd = $false }
        }
        if ($isEnd) { $ended = $true } else { $filtered.Add($item) }
    }
    $stream = $filtered.ToArray()
    # Sort the merged stream by type name (no -is/-isnot chains: Windows PowerShell 5.1 threw "Argument types do not match" on them)
    $errors = New-Object System.Collections.Generic.List[string]
    $warnings = New-Object System.Collections.Generic.List[string]
    $outputItems = New-Object System.Collections.Generic.List[object]
    foreach ($item in $stream) {
        if ($null -eq $item) { continue }
        $typeName = ''
        try { $typeName = $item.GetType().FullName } catch { $typeName = 'unknown' }
        switch ($typeName) {
            'System.Management.Automation.ErrorRecord' { $errors.Add("$item") }
            'System.Management.Automation.WarningRecord' { $warnings.Add("$($item.Message)") }
            'System.Management.Automation.InformationRecord' { }
            'System.Management.Automation.VerboseRecord' { }
            'System.Management.Automation.DebugRecord' { }
            default { $outputItems.Add($item) }
        }
    }
    $auditLogs = $outputContext.AuditLogs.ToArray()
    $auditText = ''
    $auditErrorCount = 0
    foreach ($log in $auditLogs) {
        if ($log.IsError) { $auditErrorCount++ }
        $auditText += $(if ($auditText) { ' | ' } else { '' }) + $(if ($log.IsError) { 'ERROR: ' } else { '' }) + "$($log.Message)"
    }
    [pscustomobject]@{
        Seconds        = [math]::Round($sw.Elapsed.TotalSeconds, 1)
        Ended          = $ended
        Success        = [bool]$outputContext.Success
        Audit          = $auditText
        AuditErrors    = $auditErrorCount
        Errors         = $errors.ToArray()
        Warnings       = $warnings.ToArray()
        Output         = $outputItems.ToArray()
        Permissions    = $outputContext.Permissions.ToArray()
        SubPermissions = $outputContext.SubPermissions.ToArray()
    }
}
function Get-GroupMembership([string]$GroupId, [string]$AccountId, [bool]$Expected) {
    # Exchange Online is eventually consistent: poll up to ~40 seconds until the membership matches what is expected
    $isMember = $false
    for ($i = 0; $i -lt 8; $i++) {
        $isMember = @(Get-DistributionGroupMember -Identity $GroupId -ResultSize Unlimited | Where-Object { "$($_.Guid)" -eq $AccountId }).Count -eq 1
        if ($isMember -eq $Expected) { break }
        Start-Sleep -Seconds 5
    }
    return $isMember
}
function Test-NoRawJson([string]$Text) { $Text -notmatch '\{\s*"error"' -and $Text -notmatch '"code"\s*:' }
function Get-MailboxGuid($User) {
    Connect-TestExo
    foreach ($candidate in @($User.Id, $User.Name)) {
        if ([string]::IsNullOrEmpty($candidate)) { continue }
        try { $m = Get-EXOMailbox -Identity $candidate -ErrorAction Stop; if ($m) { return "$($m.Guid)" } } catch { }
    }
    throw "No mailbox found for test user [$($User.Name)]"
}
#endregion

$user1 = $testInput.Users[1]; $user2 = $testInput.Users[2]
$created = @{ Groups = New-Object System.Collections.Generic.List[string]; Mailboxes = New-Object System.Collections.Generic.List[string] }
try {
    $acc1 = Get-MailboxGuid $user1
    $acc2 = Get-MailboxGuid $user2
    Write-Log "Test accounts: [$($user1.Name)] = $acc1, [$($user2.Name)] = $acc2"
    $resource = @{ DisplayName = $groupDisplayName; ExternalId = $departmentId }
    $smbResource = @{ DisplayName = $smbDisplayName; ExternalId = $departmentId }

    #region R: resources
    Write-Log '=== R: resources ===' 'Yellow'
    foreach ($kind in @(
            @{ Name = 'groups'; Path = 'resources\groups\resources.ps1'; Res = $resource; Prefix = 'dg_' },
            @{ Name = 'sharedMailboxes'; Path = 'resources\sharedMailboxes\resources.ps1'; Res = $smbResource; Prefix = 'smb_' })) {
        $r = Invoke-ConnectorScript -Path $kind.Path -Context @{ DryRun = $true; Resources = @($kind.Res) }
        Connect-TestExo
        Write-Check "R $($kind.Name): DryRun ran to the end, no audit errors" ($r.Ended -and $r.AuditErrors -eq 0) "errors=$($r.AuditErrors) $($r.Audit)"
        $r = Invoke-ConnectorScript -Path $kind.Path -Context @{ Resources = @($kind.Res) }
        Connect-TestExo
        Write-Check "R $($kind.Name): real run created the resource" ($r.Ended -and $r.Success) "success=$($r.Success) $(Get-FirstLine $r.Audit)"
        $r = Invoke-ConnectorScript -Path $kind.Path -Context @{ Resources = @($kind.Res) }
        Connect-TestExo
        Write-Check "R $($kind.Name): second run only correlates (nothing created)" ($r.Ended -and $r.Success -and $r.Audit -notmatch 'Created') "$($r.Audit)"
    }
    Connect-TestExo
    $groupObj = @(Get-DistributionGroup -Filter "CustomAttribute1 -eq '$departmentId'")[0]
    $smbObj = @(Get-EXORecipient -Filter "CustomAttribute1 -eq '$departmentId'" -RecipientTypeDetails SharedMailbox -Properties CustomAttribute1, CustomAttribute2, Guid)[0]
    Write-Check 'R: group exists with CustomAttribute1 and marker' ($null -ne $groupObj -and $groupObj.CustomAttribute2 -eq 'HelloID Dynamic Distribution Group') "$($groupObj.PrimarySmtpAddress) / $($groupObj.CustomAttribute2)"
    Write-Check 'R: shared mailbox exists with CustomAttribute1 and marker' ($null -ne $smbObj -and $smbObj.CustomAttribute2 -eq 'HelloID Dynamic Shared Mailbox') "$($smbObj.PrimarySmtpAddress) / $($smbObj.CustomAttribute2)"
    if ($groupObj) { $created.Groups.Add("$($groupObj.ExchangeObjectId)") }
    if ($smbObj) { $created.Mailboxes.Add("$($smbObj.Guid)") }

    # Recovery of a half created group: created without attributes
    $recName = "dg_$tag rec"
    $recAddress = "dg_$($tag)rec@$org"
    $recDisplay = "$tag rec"
    # Same address the connector would generate for DisplayName [$recDisplay]
    $expected = "dg_$(($recDisplay.Trim() -replace ' - ', '_' -replace ' ', '_'))@$org"
    $null = New-DistributionGroup -Name $recName -PrimarySmtpAddress $expected -ErrorAction Stop
    $created.Groups.Add($expected)
    $r = Invoke-ConnectorScript -Path 'resources\groups\resources.ps1' -Context @{ Resources = @(@{ DisplayName = $recDisplay; ExternalId = "$departmentId-rec" }) }
    Connect-TestExo
    $rec = Get-DistributionGroup -Identity $expected -ErrorAction Stop
    Write-Check 'R: half created group is recovered via the e-mail address (attributes set, no error)' ($r.Ended -and $r.Success -and $rec.CustomAttribute1 -eq "$departmentId-rec" -and $rec.CustomAttribute2 -eq 'HelloID Dynamic Distribution Group') "success=$($r.Success) CA1=$($rec.CustomAttribute1) $(Get-FirstLine $r.Audit)"
    #endregion R

    #region G: groups
    Write-Log '=== G: distribution groups ===' 'Yellow'
    Connect-TestExo
    $gEoid = "$($groupObj.ExchangeObjectId)"; $gGuid = "$($groupObj.Guid)"
    Write-Info 'G: ExchangeObjectId vs Guid of the test group' "ExchangeObjectId=$gEoid Guid=$gGuid equal=$($gEoid -eq $gGuid)"
    $r = Invoke-ConnectorScript -Path 'permissions\groups\permissions.ps1' -Context @{ Operation = 'permissions' }
    Connect-TestExo
    $listed = @($r.Permissions | Where-Object { $_.displayName -like "*$groupDisplayName*" })
    Write-Check 'G permissions.ps1: test group listed with ExchangeObjectId as Id' ($r.Ended -and $listed.Count -eq 1 -and "$($listed[0].identification.Id)" -eq $gEoid) "listed=$($listed.Count) id=$(if ($listed.Count -gt 0) { $listed[0].identification.Id })"

    foreach ($idKind in @(@{ Name = 'ExchangeObjectId'; Id = $gEoid }, @{ Name = 'Guid (existing entitlement)'; Id = $gGuid })) {
        $ctx = @{ Account = $acc1; Permission = @{ Id = $idKind.Id }; PermissionDisplayName = $groupDisplayName }
        $r = Invoke-ConnectorScript -Path 'permissions\groups\grantPermission.ps1' -Context $ctx
        Connect-TestExo
        $isMember = Get-GroupMembership -GroupId $gEoid -AccountId $acc1 -Expected $true
        Write-Check "G grant by $($idKind.Name): success and member" ($r.Success -and $isMember) "$(Get-FirstLine $r.Audit)"
        $r = Invoke-ConnectorScript -Path 'permissions\groups\grantPermission.ps1' -Context $ctx
        Connect-TestExo
        Write-Check "G grant again by $($idKind.Name): success (already member)" ($r.Success -and $r.AuditErrors -eq 0) "$(Get-FirstLine $r.Audit)"
        $r = Invoke-ConnectorScript -Path 'permissions\groups\revokePermission.ps1' -Context $ctx
        Connect-TestExo
        $isMember = Get-GroupMembership -GroupId $gEoid -AccountId $acc1 -Expected $false
        Write-Check "G revoke by $($idKind.Name): success and no member" ($r.Success -and -not $isMember) "$(Get-FirstLine $r.Audit)"
        $r = Invoke-ConnectorScript -Path 'permissions\groups\revokePermission.ps1' -Context $ctx
        Connect-TestExo
        Write-Check "G revoke again by $($idKind.Name): success (skipped)" ($r.Success -and $r.AuditErrors -eq 0) "$(Get-FirstLine $r.Audit)"
    }

    # Import with two members and batch size 1: every chunk must have its own accounts (no bulk needed)
    foreach ($acc in @($acc1, $acc2)) { try { Add-DistributionGroupMember -Identity $gEoid -Member $acc -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop } catch { if ($_.Exception.Message -notlike '*already a member*') { throw } } }
    foreach ($acc in @($acc1, $acc2)) { $null = Get-GroupMembership -GroupId $gEoid -AccountId $acc -Expected $true }
    $r = Invoke-ConnectorScript -Path 'permissions\groups\importPermission.ps1' -Patch @{ '$accountsBatchSize = 500' = '$accountsBatchSize = 1' }
    Connect-TestExo
    $chunks = @($r.Output | Where-Object { "$($_.PermissionReference.Id)" -eq $gEoid })
    $refs = @($chunks | ForEach-Object { ($_.AccountReferences | ForEach-Object { "$_" }) -join ',' })
    $distinct = @($refs | Select-Object -Unique).Count
    Write-Check 'G importPermission (batch size 1): 2 chunks (template pattern: the object is reused, HelloID reads it per chunk), PermissionReference = ExchangeObjectId' ($r.Ended -and $chunks.Count -ge 2) "chunks=$($chunks.Count) distinct=$distinct refs=$($refs -join ' | ')"
    for ($try = 0; $try -lt 3; $try++) {
        $r = Invoke-ConnectorScript -Path 'permissions\groups\importSubPermissions.ps1' -Patch @{ '$accountsBatchSize = 500' = '$accountsBatchSize = 1' }
        Connect-TestExo
        $chunks = @($r.Output | Where-Object { "$($_.SubPermissionReference.Id)" -eq $gEoid })
        if ($chunks.Count -ge 2) { break }
        Start-Sleep -Seconds 15
    }
    $refs = @($chunks | ForEach-Object { ($_.AccountReferences | ForEach-Object { "$_" }) -join ',' })
    $distinct = @($refs | Select-Object -Unique).Count
    Write-Check 'G importSubPermissions (batch size 1): 2 chunks, id = ExchangeObjectId' ($r.Ended -and $chunks.Count -ge 2) "chunks=$($chunks.Count) distinct=$distinct"
    foreach ($acc in @($acc1, $acc2)) { try { Remove-DistributionGroupMember -Identity $gEoid -Member $acc -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop } catch { if ($_.Exception.Message -notlike "*isn't a member*" -and $_.Exception.Message -notlike '*is not a member*') { throw } } }

    # Sub permissions (dynamic): grant for department, revoke
    $contract = @{ ExternalId = 'C1'; Context = @{ InConditions = $true }; Department = @{ ExternalId = $departmentId; DisplayName = $groupDisplayName } }
    $r = Invoke-ConnectorScript -Path 'permissions\groups\subPermissions.ps1' -Context @{ Account = $acc1; Operation = 'grant'; Contracts = @($contract) }
    Connect-TestExo
    $isMember = Get-GroupMembership -GroupId $gEoid -AccountId $acc1 -Expected $true
    Write-Check 'G subPermissions grant: member, sub permission reference = ExchangeObjectId' ($r.Ended -and $r.Success -and $isMember -and @($r.SubPermissions | Where-Object { "$($_.Reference.Id)" -eq $gEoid }).Count -eq 1) "$(Get-FirstLine $r.Audit)"
    $current = @(@{ Reference = @{ Id = $gGuid }; DisplayName = $groupDisplayName })   # existing entitlement on Guid
    $r = Invoke-ConnectorScript -Path 'permissions\groups\subPermissions.ps1' -Context @{ Account = $acc1; Operation = 'update'; Contracts = @($contract); CurrentPermissions = $current }
    Connect-TestExo
    $isMember = Get-GroupMembership -GroupId $gEoid -AccountId $acc1 -Expected $true
    Write-Check 'G subPermissions update with an existing Guid entitlement: no error, still member' ($r.Ended -and $r.Success -and $isMember) "$(Get-FirstLine $r.Audit)"
    $r = Invoke-ConnectorScript -Path 'permissions\groups\subPermissions.ps1' -Context @{ Account = $acc1; Operation = 'revoke'; CurrentPermissions = @(@{ Reference = @{ Id = $gEoid }; DisplayName = $groupDisplayName }) }
    Connect-TestExo
    $isMember = Get-GroupMembership -GroupId $gEoid -AccountId $acc1 -Expected $false
    Write-Check 'G subPermissions revoke: no member' ($r.Ended -and $r.Success -and -not $isMember) "$(Get-FirstLine $r.Audit)"
    #endregion G

    #region S: shared mailboxes
    Write-Log '=== S: shared mailboxes ===' 'Yellow'
    Connect-TestExo
    $smbGuid = "$($smbObj.Guid)"
    $ctx = @{ Account = $acc1; Permission = @{ id = $smbGuid }; PermissionDisplayName = $smbDisplayName }
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\grantPermission.ps1' -Context $ctx
    Connect-TestExo
    for ($i = 0; $i -lt 8; $i++) {
        $full = @(Get-EXOMailboxPermission -Identity $smbGuid -ResultSize Unlimited | Where-Object { $_.AccessRights -contains 'FullAccess' -and $_.Deny -eq $false -and $_.User -notlike 'NT AUTHORITY*' })
        $sendAs = @(Get-EXORecipientPermission -Identity $smbGuid -ResultSize Unlimited | Where-Object { $_.AccessRights -contains 'SendAs' -and $_.Trustee -notlike 'NT AUTHORITY*' })
        if ($full.Count -eq 1 -and $sendAs.Count -eq 1) { break }
        Start-Sleep -Seconds 5
    }
    Write-Check 'S grant FullAccess + SendAs: success, rights present' ($r.Success -and $full.Count -eq 1 -and $sendAs.Count -eq 1) "full=$($full.Count) sendAs=$($sendAs.Count) $(Get-FirstLine $r.Audit)"
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\grantPermission.ps1' -Context $ctx
    Connect-TestExo
    Write-Check 'S grant again: success, no error' ($r.Success -and $r.AuditErrors -eq 0) "$($r.Audit)"
    Write-Info 'S grant again: observed behaviour (message/warnings)' "audit=[$($r.Audit)] warnings=[$(($r.Warnings | Select-Object -First 3) -join ' / ')]"

    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\importPermission.ps1'
    Connect-TestExo
    $imp = @($r.Output | Where-Object { "$($_.PermissionReference.Id)" -eq $smbGuid })
    $hasAcc = @($imp | ForEach-Object { $_.AccountReferences } | Where-Object { "$_" -eq $acc1 }).Count -ge 1
    Write-Check 'S importPermission: test mailbox imported with FullAccess account' ($r.Ended -and $imp.Count -ge 1 -and $hasAcc) "chunks=$($imp.Count)"
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\importSubPermissions.ps1'
    Connect-TestExo
    $impSend = @($r.Output | Where-Object { "$($_.SubPermissionReference.Id)" -eq "SendAs-$smbGuid" })
    $hasSend = @($impSend | ForEach-Object { $_.AccountReferences } | Where-Object { "$_" -eq $acc1 }).Count -ge 1
    Write-Check 'S importSubPermissions: SendAs of the test mailbox imported (per mailbox on Guid)' ($r.Ended -and $impSend.Count -ge 1 -and $hasSend) "chunks=$($impSend.Count) errors=$(Get-FirstLine ($r.Errors -join ' '))"

    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\revokePermission.ps1' -Context $ctx
    Connect-TestExo
    for ($i = 0; $i -lt 8; $i++) {
        $full = @(Get-EXOMailboxPermission -Identity $smbGuid -ResultSize Unlimited | Where-Object { $_.AccessRights -contains 'FullAccess' -and $_.User -notlike 'NT AUTHORITY*' })
        $sendAs = @(Get-EXORecipientPermission -Identity $smbGuid -ResultSize Unlimited | Where-Object { $_.AccessRights -contains 'SendAs' -and $_.Trustee -notlike 'NT AUTHORITY*' })
        if ($full.Count -eq 0 -and $sendAs.Count -eq 0) { break }
        Start-Sleep -Seconds 5
    }
    Write-Check 'S revoke: success, rights gone' ($r.Success -and $full.Count -eq 0 -and $sendAs.Count -eq 0) "full=$($full.Count) sendAs=$($sendAs.Count) $(Get-FirstLine $r.Audit)"
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\revokePermission.ps1' -Context $ctx
    Connect-TestExo
    Write-Check 'S revoke again: success (skipped), no error' ($r.Success -and $r.AuditErrors -eq 0) "$($r.Audit)"
    Write-Info 'S revoke again: observed behaviour' "audit=[$($r.Audit)] errors=[$(($r.Errors | Select-Object -First 2) -join ' / ')]"

    # Sub permissions (dynamic): grant for department
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\subPermission.ps1' -Context @{ Account = $acc1; Operation = 'grant'; Contracts = @($contract) }
    Connect-TestExo
    for ($i = 0; $i -lt 8; $i++) {
        $full = @(Get-EXOMailboxPermission -Identity $smbGuid -ResultSize Unlimited | Where-Object { $_.AccessRights -contains 'FullAccess' -and $_.User -notlike 'NT AUTHORITY*' })
        if ($full.Count -eq 1) { break }
        Start-Sleep -Seconds 5
    }
    Write-Check 'S subPermission grant: FullAccess present' ($r.Ended -and $r.Success -and $full.Count -eq 1) "$(Get-FirstLine $r.Audit)"
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\subPermission.ps1' -Context @{ Account = $acc1; Operation = 'grant'; Contracts = @($contract) }
    Connect-TestExo
    Write-Check 'S subPermission grant again: success (already has the permission)' ($r.Ended -and $r.Success -and $r.AuditErrors -eq 0) "$($r.Audit)"
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\subPermission.ps1' -Context @{ Account = $acc1; Operation = 'revoke'; CurrentPermissions = @(@{ Reference = @{ Id = "FullAccess-$smbGuid" }; DisplayName = "FullAccess-$smbDisplayName" }, @{ Reference = @{ Id = "SendAs-$smbGuid" }; DisplayName = "SendAs-$smbDisplayName" }) }
    Connect-TestExo
    for ($i = 0; $i -lt 8; $i++) {
        $full = @(Get-EXOMailboxPermission -Identity $smbGuid -ResultSize Unlimited | Where-Object { $_.AccessRights -contains 'FullAccess' -and $_.User -notlike 'NT AUTHORITY*' })
        if ($full.Count -eq 0) { break }
        Start-Sleep -Seconds 5
    }
    Write-Check 'S subPermission revoke (SendAs was never granted via this call: already gone): success, FullAccess gone' ($r.Ended -and $r.Success -and $full.Count -eq 0) "$($r.Audit)"
    #endregion S

    #region E: readable errors
    Write-Log '=== E: errors ===' 'Yellow'
    $r = Invoke-ConnectorScript -Path 'permissions\sharedMailboxes\grantPermission.ps1' -Context @{ Account = $acc1; Permission = @{ id = '00000000-0000-0000-0000-000000000001' }; PermissionDisplayName = 'does not exist' }
    Connect-TestExo
    Write-Check 'E grant on a non-existing mailbox: an error in the audit log, no raw JSON' ($r.AuditErrors -ge 1 -and (Test-NoRawJson $r.Audit)) "$(Get-FirstLine $r.Audit)"
    #endregion E
}
catch {
    Write-Check 'test ran to the end' $false "stopped: $(Get-FirstLine $_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))"
}
finally {
    Write-Log '=== cleanup ===' 'Yellow'
    try {
        Connect-TestExo
        foreach ($m in $created.Mailboxes) { try { Remove-Mailbox -Identity $m -Confirm:$false -ErrorAction Stop; Write-Log "Removed shared mailbox $m" } catch { Write-Log "Cleanup mailbox $m failed: $(Get-FirstLine $_.Exception.Message)" 'Red' } }
        foreach ($g in $created.Groups) { try { Remove-DistributionGroup -Identity $g -Confirm:$false -BypassSecurityGroupManagerCheck -ErrorAction Stop; Write-Log "Removed group $g" } catch { Write-Log "Cleanup group $g failed: $(Get-FirstLine $_.Exception.Message)" 'Red' } }
        Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue
    }
    catch { Write-Log "Cleanup failed: $(Get-FirstLine $_.Exception.Message)" 'Red' }
    $script:verdicts | Export-Csv -LiteralPath (Join-Path $runFolder 'checks.csv') -NoTypeInformation
    $failed = @($script:verdicts | Where-Object { $_.Result -eq 'FAIL' })
    $counted = @($script:verdicts | Where-Object { $_.Result -ne 'INFO' })
    Write-Log ("Result: {0} of {1} checks passed{2}" -f ($counted.Count - $failed.Count), $counted.Count, $(if ($failed) { " - FAIL: $(($failed.Check) -join '; ')" })) $(if ($failed) { 'Red' } else { 'Green' })
    Write-Log "Log: $logPath"
}
