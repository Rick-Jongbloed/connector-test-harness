<#
.SYNOPSIS
    Live test (task 18) of the scripts ported from the Exchange Online connector, on the test tenant. Creates its own
    distribution groups and shared mailboxes with the connector resource scripts, runs the dynamic permission scripts
    on a test user, and removes everything it created at the end (also after an error).

      R   resources/exchangeGroups and resources/sharedMailboxes: DryRun (nothing created), real run (repeated until all
          resources are created, max. 6 runs), run again (only correlates). Verifies name, e-mail address,
          CustomAttribute1 and CustomAttribute2 with the module. This also verifies the beta endpoint for -Filter on
          Get-DistributionGroup / Get-Mailbox and CustomAttribute1 on Set-DistributionGroup / Set-Mailbox.
      SG  permissions/exchangeGroups/subPermissions: grant (department A), update (A -> B), subPermissionsImport, revoke
      SM  permissions/sharedMailboxes/subPermissions for FullAccess, SendAs and SendOnBehalf: grant (A), update (A -> B),
          subPermissionsImport, revoke

    The test user is Users[1] of testinput.json (an existing account with a mailbox; it is only given and stripped of
    rights on the objects of this run). Writes results\<timestamp>_ExOPortLive\exoport.log and checks.csv.
#>
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),
    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json'),
    # git pull (fast-forward only) of the connector repo before the test
    [switch]$Pull
)

if ($Pull) {
    $pullOutput = & git -C $RepoPath pull --ff-only 2>&1
    Write-Host "git pull: $(($pullOutput | Select-Object -Last 1))"
}

. (Join-Path $PSScriptRoot 'EntraTestCommon.ps1') -RunName 'ExOPortLive' -LogName 'exoport.log'

#region setup
$testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
$userId = "$(@($testInput.Users)[1].Id)".Trim()
$userName = "$(@($testInput.Users)[1].Name)"
$stamp = Get-Date -Format 'MMddHHmmss'
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Repo $branch@$commit | test objects: *HelloID Port $stamp* | test user $userName ($userId)" 'Cyan'

$resA = @{ ExternalId = "hlxa$stamp"; DisplayName = "HelloID Port $stamp A" }
$resB = @{ ExternalId = "hlxb$stamp"; DisplayName = "HelloID Port $stamp B (é)" }
$domain = $configuration.Organization
function Get-ExpectedAddress([string]$Prefix, [string]$DisplayName) {
    # Same as Get-SanitizedGroupName in the resource scripts (only what these test names need)
    $name = ($DisplayName.Trim() -replace ' - ', '_' -replace '[()]', '' -replace ' ', '_').Normalize([Text.NormalizationForm]::FormD) -replace '\p{Mn}', ''
    "$Prefix$($name -replace '[^A-Za-z0-9._-]', '')@$domain"
}
function New-ContractPerson([string[]]$Departments) {
    [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = "port$stamp"; Contracts = @($Departments | ForEach-Object {
                    [pscustomobject]@{ ExternalId = "c$_"; Context = [pscustomobject]@{ InConditions = $true }; Department = [pscustomobject]@{ ExternalId = $_; DisplayName = $_ } } }) } }
}
# Not piped into Select-Object -First (see Test-EntraLifecycle.ps1)
function Get-DgOrNull([string]$Ca1) { @(Get-DistributionGroup -Filter "CustomAttribute1 -eq '$Ca1'" -ErrorAction SilentlyContinue)[0] }
function Get-SmbOrNull([string]$Ca1) { @(Get-Mailbox -Filter "CustomAttribute1 -eq '$Ca1'" -RecipientTypeDetails SharedMailbox -ErrorAction SilentlyContinue)[0] }
function Test-DgMember([string]$GroupId) { @(Get-DistributionGroupMember -Identity $GroupId -ResultSize Unlimited -ErrorAction Stop | ForEach-Object { "$($_.ExternalDirectoryObjectId)" }) -contains $userId }
function Test-SmbRight([string]$MailboxId, [string]$Type) {
    switch ($Type) {
        'FullAccess' { @(Get-MailboxPermission -Identity $MailboxId -ErrorAction Stop | Where-Object { -not $_.IsInherited -and -not $_.Deny -and "$($_.AccessRights)" -match 'FullAccess' -and $_.User -eq $userName }).Count -gt 0 }
        'SendAs' { @(Get-RecipientPermission -Identity $MailboxId -ErrorAction Stop | Where-Object { -not $_.IsInherited -and "$($_.AccessRights)" -match 'SendAs' -and $_.Trustee -eq $userName }).Count -gt 0 }
        'SendOnBehalf' {
            # GrantSendOnBehalfTo holds the name of the mailbox (sometimes another identity): compare with all of them
            $userMailbox = @(Get-EXOMailbox -Identity $userId -ErrorAction Stop)[0]
            $names = @("$($userMailbox.Identity)", "$($userMailbox.Name)", "$($userMailbox.Alias)", "$($userMailbox.DisplayName)", "$($userMailbox.UserPrincipalName)", $userId) | Where-Object { $_ }
            $trustees = @((Get-Mailbox -Identity $MailboxId -ErrorAction Stop).GrantSendOnBehalfTo | ForEach-Object { "$_" })
            @($trustees | Where-Object { $_ -in $names }).Count -gt 0
        }
    }
}
$createdGroups = [System.Collections.Generic.List[object]]::new()
$createdMailboxes = [System.Collections.Generic.List[object]]::new()
#endregion

try {
    #region R: resources
    foreach ($kind in @(
            @{ Name = 'exchangeGroups'; Script = 'resources/exchangeGroups/resources.ps1'; Prefix = 'dg_'; Marker = 'HelloID Dynamic Distribution Group'; Get = ${function:Get-DgOrNull}; Id = 'ExchangeObjectId'; List = $createdGroups },
            @{ Name = 'sharedMailboxes'; Script = 'resources/sharedMailboxes/resources.ps1'; Prefix = 'smb_'; Marker = 'HelloID Dynamic Shared Mailbox'; Get = ${function:Get-SmbOrNull}; Id = 'ExternalDirectoryObjectId'; List = $createdMailboxes })) {
        Write-Log "--- R $($kind.Name)" 'Cyan'
        try {
            $r = Invoke-ConnectorScript $kind.Script @{ DryRun = $true; Resources = @($resA, $resB, $resA) }
            Write-Check "R $($kind.Name) DryRun: success, nothing created" ($r.Success -and -not (& $kind.Get $resA.ExternalId) -and -not (& $kind.Get $resB.ExternalId)) "$($r.Seconds) s | $(Get-FirstLine (@($r.Warnings | Where-Object { $_ -match 'DryRun' })[0]))" $r
            Write-Detail $r

            # Real: repeated like the HelloID resource schedule until both exist with the attributes (time limit per run)
            $runs = 0; $allAudits = [System.Collections.Generic.List[string]]::new(); $runErrors = 0
            do {
                $runs++
                $r = Invoke-ConnectorScript $kind.Script @{ Resources = @($resA, $resB, $resA) }
                Write-Log "    run $($runs): success=$($r.Success) $($r.Seconds) s | $(Get-FirstLine $r.Audit)"
                Write-Detail $r
                $allAudits.Add($r.Audit); if (-not $r.Success) { $runErrors++ }
                $objA = & $kind.Get $resA.ExternalId; $objB = & $kind.Get $resB.ExternalId
                foreach ($o in @($objA, $objB)) { if ($o -and "$($o.Guid)" -notin @($kind.List | ForEach-Object { "$($_.Guid)" })) { $kind.List.Add($o) } }
                if (-not ($objA -and $objB)) { Start-Sleep -Seconds 15 }
            } while (-not ($objA -and $objB) -and $runs -lt 6)
            Write-Check "R $($kind.Name) real: both created within $runs run(s)" ($objA -and $objB) "run errors: $runErrors | $((($allAudits -join ' | ') -split ' \| ' | Select-Object -First 4) -join ' | ')" ([pscustomobject]@{ Audit = ($allAudits -join ' '); Errors = @() })
            if ($objA -and $objB) {
                $expectedA = Get-ExpectedAddress $kind.Prefix $resA.DisplayName; $expectedB = Get-ExpectedAddress $kind.Prefix $resB.DisplayName
                Write-Check "R $($kind.Name) name, address, CustomAttribute1/2" ($objA.DisplayName -eq "$($kind.Prefix)$($resA.DisplayName)" -and $objB.DisplayName -eq "$($kind.Prefix)$($resB.DisplayName)" -and "$($objA.PrimarySmtpAddress)" -eq $expectedA -and "$($objB.PrimarySmtpAddress)" -eq $expectedB -and $objA.CustomAttribute2 -eq $kind.Marker -and $objB.CustomAttribute2 -eq $kind.Marker) "$($objA.DisplayName) <$($objA.PrimarySmtpAddress)> | $($objB.DisplayName) <$($objB.PrimarySmtpAddress)> (expected $expectedB) | CA2 $($objB.CustomAttribute2)"
                $r = Invoke-ConnectorScript $kind.Script @{ Resources = @($resA, $resB) }
                Write-Check "R $($kind.Name) run again: only correlates" ($r.Success -and $r.Audit -notmatch 'Created') "$($r.Seconds) s | $(Get-FirstLine (@($r.Info | Where-Object { $_ -match '^Resources:' })[0]))" $r
                Write-Detail $r
            }
        }
        catch { Write-SectionError "R $($kind.Name)" $_ }
    }
    #endregion

    #region SG: exchangeGroups subPermissions
    Write-Log '--- SG exchangeGroups subPermissions' 'Cyan'
    try {
        $gA = Get-DgOrNull $resA.ExternalId; $gB = Get-DgOrNull $resB.ExternalId
        if (-not ($gA -and $gB)) { Write-Skip 'SG exchangeGroups subPermissions' 'the groups of R were not created' }
        else {
            $script = 'permissions/exchangeGroups/subPermissions.ps1'
            $r = Invoke-ConnectorScript $script @{ Operation = 'grant'; Account = $userId; DryRun = $true } (New-ContractPerson @($resA.ExternalId))
            Write-Check 'SG DryRun grant: success, no member' ($r.Success -and -not (Test-DgMember $gA.ExchangeObjectId)) "$($r.Seconds) s | sub: $($r.SubPermissions.DisplayName -join ', ')" $r
            $r = Invoke-ConnectorScript $script @{ Operation = 'grant'; Account = $userId } (New-ContractPerson @($resA.ExternalId))
            $ok = Wait-Until { Test-DgMember $gA.ExchangeObjectId } 60
            Write-Check 'SG grant A: member of group A' ($r.Success -and $ok -and "$($r.SubPermissions[0].Reference.Id)" -eq "$($gA.ExchangeObjectId)") "$($r.Seconds) s | $(Get-FirstLine $r.Audit)" $r
            Write-Detail $r
            $current = @($r.SubPermissions)
            $r = Invoke-ConnectorScript $script @{ Operation = 'update'; Account = $userId; CurrentPermissions = $current } (New-ContractPerson @($resB.ExternalId))
            $okB = Wait-Until { Test-DgMember $gB.ExchangeObjectId } 60
            $okA = Wait-Until { -not (Test-DgMember $gA.ExchangeObjectId) } 60
            Write-Check 'SG update A -> B: member of B, not of A' ($r.Success -and $okA -and $okB) "$($r.Seconds) s | $(Get-FirstLine $r.Audit)" $r
            Write-Detail $r
            $current = @($r.SubPermissions)
            $r = Invoke-ConnectorScript 'permissions/exchangeGroups/subPermissionsImport.ps1' @{ Operation = 'import' }
            $rows = @($r.Output | Where-Object { $_ -is [hashtable] -and "$($_.SubPermissionReference.Id)" -in @("$($gA.ExchangeObjectId)", "$($gB.ExchangeObjectId)") })
            Write-Check 'SG subPermissionsImport: group B with the user, group A without' ($rows.Count -eq 1 -and "$($rows[0].SubPermissionReference.Id)" -eq "$($gB.ExchangeObjectId)" -and $rows[0].AccountReferences -contains $userId -and $rows[0].PermissionReference.Reference -eq 'exchangeGroups') "$($r.Seconds) s | rows of this run: $($rows.Count) | $($rows | ForEach-Object { $_.SubPermissionDisplayName }) | errors: $(Get-FirstLine ($r.Errors -join ' '))" $r
            $r = Invoke-ConnectorScript $script @{ Operation = 'revoke'; Account = $userId; CurrentPermissions = $current } (New-ContractPerson @($resB.ExternalId))
            $okB = Wait-Until { -not (Test-DgMember $gB.ExchangeObjectId) } 60
            Write-Check 'SG revoke: no longer member of B' ($r.Success -and $okB) "$($r.Seconds) s | $(Get-FirstLine $r.Audit)" $r
            $r = Invoke-ConnectorScript $script @{ Operation = 'revoke'; Account = $userId; CurrentPermissions = $current } (New-ContractPerson @($resB.ExternalId))
            Write-Check 'SG revoke again: success (already removed)' $r.Success "$(Get-FirstLine $r.Audit)" $r
            $r = Invoke-ConnectorScript $script @{ Operation = 'grant'; Account = $userId } (New-ContractPerson @("none$stamp"))
            Write-Check 'SG department without group: error + placeholder' (-not $r.Success -and $r.Audit -match 'No Exchange Online group found' -and $r.SubPermissions[0].DisplayName -eq 'No permissions defined') "$(Get-FirstLine $r.Audit)"
        }
    }
    catch { Write-SectionError 'SG' $_ }
    #endregion

    #region SM: sharedMailboxes subPermissions
    Write-Log '--- SM sharedMailboxes subPermissions' 'Cyan'
    try {
        $mA = Get-SmbOrNull $resA.ExternalId; $mB = Get-SmbOrNull $resB.ExternalId
        if (-not ($mA -and $mB -and $mA.ExternalDirectoryObjectId -and $mB.ExternalDirectoryObjectId)) {
            # The ExternalDirectoryObjectId is filled after the sync to Entra ID
            [void](Wait-Until { (Get-SmbOrNull $resA.ExternalId).ExternalDirectoryObjectId -and (Get-SmbOrNull $resB.ExternalId).ExternalDirectoryObjectId } 180 10)
            $mA = Get-SmbOrNull $resA.ExternalId; $mB = Get-SmbOrNull $resB.ExternalId
        }
        if (-not ($mA.ExternalDirectoryObjectId -and $mB.ExternalDirectoryObjectId)) { Write-Skip 'SM sharedMailboxes subPermissions' 'the shared mailboxes of R were not created or have no ExternalDirectoryObjectId' }
        else {
            $script = 'permissions/sharedMailboxes/subPermissions.ps1'
            $allRows = @()
            foreach ($type in 'FullAccess', 'SendAs', 'SendOnBehalf') {
                $perm = @{ Reference = $type }
                $r = Invoke-ConnectorScript $script @{ Operation = 'grant'; Account = $userId; Permission = $perm } (New-ContractPerson @($resA.ExternalId))
                $ok = Wait-Until { Test-SmbRight $mA.ExternalDirectoryObjectId $type } 90
                Write-Check "SM $type grant A" ($r.Success -and $ok -and $r.SubPermissions[0].Reference.Permission -eq $type) "$($r.Seconds) s | $($r.SubPermissions.DisplayName -join ', ') | $(Get-FirstLine $r.Audit)" $r
                Write-Detail $r
                $current = @($r.SubPermissions)
                $r = Invoke-ConnectorScript $script @{ Operation = 'update'; Account = $userId; Permission = $perm; CurrentPermissions = $current } (New-ContractPerson @($resB.ExternalId))
                $okB = Wait-Until { Test-SmbRight $mB.ExternalDirectoryObjectId $type } 90
                $okA = Wait-Until { -not (Test-SmbRight $mA.ExternalDirectoryObjectId $type) } 90
                Write-Check "SM $type update A -> B" ($r.Success -and $okA -and $okB) "$($r.Seconds) s | $(Get-FirstLine $r.Audit)" $r
                Write-Detail $r
                $currentByType = @($r.SubPermissions)
                Set-Variable -Name "current_$type" -Value $currentByType
            }
            # Import while the user has all three rights on B
            $r = Invoke-ConnectorScript 'permissions/sharedMailboxes/subPermissionsImport.ps1' @{ Operation = 'import' }
            $rows = @($r.Output | Where-Object { $_ -is [hashtable] -and "$($_.SubPermissionReference.Id)" -in @("$($mA.ExternalDirectoryObjectId)", "$($mB.ExternalDirectoryObjectId)") })
            $types = @($rows | Where-Object { $_.AccountReferences -contains $userId } | ForEach-Object { $_.SubPermissionReference.Permission } | Sort-Object)
            Write-Check 'SM subPermissionsImport: FA, SA and SOB on B for the user, nothing on A' (($types -join ',') -eq 'FullAccess,SendAs,SendOnBehalf' -and @($rows | Where-Object { "$($_.SubPermissionReference.Id)" -eq "$($mA.ExternalDirectoryObjectId)" -and $_.AccountReferences -contains $userId }).Count -eq 0 -and @($rows | Where-Object { $_.PermissionReference.Reference -ne $_.SubPermissionReference.Permission }).Count -eq 0) "$($r.Seconds) s | user rows: $($types -join ',') | errors: $(Get-FirstLine ($r.Errors -join ' '))" $r
            foreach ($type in 'FullAccess', 'SendAs', 'SendOnBehalf') {
                $current = Get-Variable -Name "current_$type" -ValueOnly
                $r = Invoke-ConnectorScript $script @{ Operation = 'revoke'; Account = $userId; Permission = @{ Reference = $type }; CurrentPermissions = $current } (New-ContractPerson @($resB.ExternalId))
                $ok = Wait-Until { -not (Test-SmbRight $mB.ExternalDirectoryObjectId $type) } 90
                Write-Check "SM $type revoke" ($r.Success -and $ok) "$($r.Seconds) s | $(Get-FirstLine $r.Audit)" $r
                Write-Detail $r
            }
        }
    }
    catch { Write-SectionError 'SM' $_ }
    #endregion

}
catch {
    Write-Log "FATAL: $(Get-FirstLine $_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    $script:verdicts.Add([pscustomobject]@{ Check = 'test run'; Result = 'FAIL'; Detail = "stopped: $(Get-FirstLine $_.Exception.Message)" })
}
finally {
    #region cleanup: everything this run created
    Write-Log '--- cleanup' 'Cyan'
    $cleanupErrors = [System.Collections.Generic.List[string]]::new()
    # Everything with the name of this run, also objects the test did not see (for example after a failed run)
    $left = @(Get-Recipient -Filter "DisplayName -like '*HelloID Port $stamp*'" -ResultSize Unlimited -ErrorAction SilentlyContinue)
    $smbIds = [System.Collections.Generic.List[string]]::new()
    foreach ($o in $left) {
        try {
            if ("$($o.RecipientTypeDetails)" -eq 'SharedMailbox') {
                if ($o.ExternalDirectoryObjectId) { $smbIds.Add("$($o.ExternalDirectoryObjectId)") }
                Remove-Mailbox -Identity "$($o.Guid)" -Confirm:$false -ErrorAction Stop
            }
            else { Remove-DistributionGroup -Identity "$($o.Guid)" -Confirm:$false -BypassSecurityGroupManagerCheck -ErrorAction Stop }
            Write-Log "Removed $($o.RecipientTypeDetails) $($o.DisplayName)"
        }
        catch { $cleanupErrors.Add("remove $($o.DisplayName): $(Get-FirstLine $_.Exception.Message)") }
    }
    # A removed shared mailbox leaves its Entra ID account in the recycle bin: purge it
    if ($smbIds.Count) { Start-Sleep -Seconds 30 }
    foreach ($id in $smbIds) {
        $done = $false; $lastError = 'not found in the recycle bin'
        for ($try = 1; $try -le 6 -and -not $done; $try++) {
            try { Invoke-Graph "/directory/deletedItems/$id" 'DELETE' | Out-Null; $done = $true }
            catch { $lastError = "$(Get-StatusCode $_) $(Get-FirstLine $_.Exception.Message)"; if ((Get-StatusCode $_) -eq 403) { break }; Start-Sleep -Seconds 15 }
        }
        if (-not $done) { $cleanupErrors.Add("purge ${id}: $lastError (stays in the recycle bin for 30 days)") }
    }
    Start-Sleep -Seconds 5
    $stillLeft = @(Get-Recipient -Filter "DisplayName -like '*HelloID Port $stamp*'" -ResultSize Unlimited -ErrorAction SilentlyContinue)
    Write-Check 'cleanup: no test groups or shared mailboxes left' ($stillLeft.Count -eq 0) "found $($left.Count), left $($stillLeft.Count)"
    Write-Check 'cleanup: removed and purged' ($cleanupErrors.Count -eq 0) "$(if ($cleanupErrors.Count) { $cleanupErrors -join '; ' } else { 'ok' })" ([pscustomobject]@{ Audit = ($cleanupErrors -join ' '); Errors = @() })
    #endregion
    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
    Write-Summary
}
