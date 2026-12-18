<#
.SYNOPSIS
    Mock suite (no tenant) for the scripts ported from the Exchange Online connector:
    resources/exchangeGroups, resources/sharedMailboxes, permissions/exchangeGroups/subPermissions(+Import),
    permissions/sharedMailboxes/subPermissions(+Import). Runs each script against an in-memory Exchange Admin API.
#>
param(
    [string]$RepoPath = (Join-Path $PSScriptRoot 'fakerepo')
)
$ErrorActionPreference = 'Continue'
$InformationPreference = 'SilentlyContinue'

$rsa = [System.Security.Cryptography.RSA]::Create(2048)
$req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=test', $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
$cert = $req.CreateSelfSigned([datetimeoffset]::Now.AddDays(-1), [datetimeoffset]::Now.AddDays(1))
$pfx = [Convert]::ToBase64String($cert.Export('Pfx', 'pw'))
$tenant = '00000000-1111-2222-3333-444444444444'

function New-Store {
    $global:store = @{
        Groups    = [System.Collections.Generic.List[object]]::new()
        Mailboxes = [System.Collections.Generic.List[object]]::new()
        Members   = @{}   # groupId -> list of member ids
        MbxPerm   = @{}   # "mbxId|user|type" -> $true
        Users     = @([pscustomobject]@{ ExternalDirectoryObjectId = 'user-1'; UserPrincipalName = 'user1@contoso.onmicrosoft.com'; Identity = 'user1'; DisplayName = 'User 1'; RecipientTypeDetails = 'UserMailbox' })
        Calls     = [System.Collections.Generic.List[string]]::new()
        SetNotFoundFirst = 0
    }
}

function Test-Filter($object, [string]$filter) {
    if ([string]::IsNullOrEmpty($filter)) { return $true }
    foreach ($part in ($filter -split ' -and ')) {
        if ($part -match "^\s*(\w+) -(eq|ne) '((?:[^']|'')*)'\s*$") {
            $value = "$($object.($Matches[1]))"; $want = $Matches[3] -replace "''", "'"
            if ($Matches[2] -eq 'eq' -and $value -ne $want) { return $false }
            if ($Matches[2] -eq 'ne' -and $value -eq $want) { return $false }
        }
        else { throw "mock: unsupported filter part [$part]" }
    }
    $true
}

function global:Invoke-RestMethod {
    param($Uri, $Method, $Headers, $ContentType, $Body, $TimeoutSec)
    if ($Uri -like '*login.microsoftonline.com*') { return [pscustomobject]@{ access_token = 'token' } }
    if ($Uri -like '*$batch') {
        $requests = ([System.Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json -AsHashtable).requests
        $responses = foreach ($sub in $requests) {
            $subBody = [System.Text.Encoding]::UTF8.GetBytes(($sub.body | ConvertTo-Json -Depth 10 -Compress))
            $res = Invoke-RestMethod -Uri $sub.url -Method Post -Headers $Headers -Body $subBody
            [pscustomobject]@{ id = $sub.id; status = 200; body = $res }
        }
        return [pscustomobject]@{ responses = @($responses) }
    }
    if ($Headers['X-AnchorMailbox'] -notlike 'APP:SystemMailbox*@*' -and $Headers['X-AnchorMailbox'] -notlike 'Oid:*@*') { throw 'bad anchor' }
    $json = [System.Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json -AsHashtable
    $cmd = $json.CmdletInput.CmdletName; $p = $json.CmdletInput.Parameters
    $global:store.Calls.Add("$cmd $(($p.Keys | Sort-Object | ForEach-Object { "$_=$($p[$_])" }) -join ' ')")
    $ok = { param($v) [pscustomobject]@{ value = @($v) } }
    $err = { param($t) [pscustomobject]@{ value = @(); '@adminapi.errors' = @($t) } }
    switch ($cmd) {
        'Get-DistributionGroup' { return & $ok @($global:store.Groups | Where-Object { Test-Filter $_ $p.Filter }) }
        'Get-Mailbox' {
            $all = @($global:store.Mailboxes | ForEach-Object {
                    $id = $_.ExternalDirectoryObjectId
                    $sob = @($global:store.MbxPerm.Keys | Where-Object { $_ -like "$id|*|SendOnBehalf" } | ForEach-Object { $u = ($_ -split '\|')[1]; ($global:store.Users | Where-Object ExternalDirectoryObjectId -eq $u).Identity })
                    $_ | Add-Member -NotePropertyName GrantSendOnBehalfTo -NotePropertyValue $sob -Force -PassThru
                    $_ | Add-Member -NotePropertyName Identity -NotePropertyValue $_.DisplayName -Force
                })
            if ([string]::IsNullOrEmpty($p.Filter)) { $all += $global:store.Users }
            return & $ok @($all | Where-Object { Test-Filter $_ $p.Filter })
        }
        'New-DistributionGroup' {
            $o = [pscustomobject]@{ ExchangeObjectId = [guid]::NewGuid().ToString(); Guid = $null; DisplayName = $p.DisplayName; PrimarySmtpAddress = $p.PrimarySmtpAddress; CustomAttribute1 = ''; CustomAttribute2 = ''; IsDirSynced = $false; RecipientTypeDetails = 'MailUniversalDistributionGroup' }
            $global:store.Groups.Add($o); return & $ok $o
        }
        'New-Mailbox' {
            $o = [pscustomobject]@{ ExternalDirectoryObjectId = [guid]::NewGuid().ToString(); DisplayName = $p.DisplayName; PrimarySmtpAddress = $p.PrimarySmtpAddress; CustomAttribute1 = ''; CustomAttribute2 = ''; RecipientTypeDetails = 'SharedMailbox' }
            $global:store.Mailboxes.Add($o); return & $ok $o
        }
        'Set-Mailbox' {
            if ($p.ContainsKey('GrantSendOnBehalfTo')) {
                $k = "$($p.Identity)|$(@(@($p.GrantSendOnBehalfTo['add']) + @($p.GrantSendOnBehalfTo['remove']) | Where-Object { $_ })[0])|SendOnBehalf"
                if ($p.GrantSendOnBehalfTo['add']) { $global:store.MbxPerm[$k] = $true } else { $global:store.MbxPerm.Remove($k) }
                return & $ok @()
            }
            if ($global:store.SetNotFoundFirst -gt 0) { $global:store.SetNotFoundFirst--; return & $err "The operation couldn't be performed because object '$($p.Identity)' couldn't be found." }
            $o = $global:store.Mailboxes | Where-Object { $_.PrimarySmtpAddress -eq $p.Identity }
            if (-not $o) { return & $err "object '$($p.Identity)' couldn't be found." }
            foreach ($k in $p.Keys) { if ($k -like 'CustomAttribute*') { $o.$k = $p[$k] } }
            return & $ok @()
        }
        { $_ -in 'Add-MailboxPermission', 'Add-RecipientPermission' } {
            $type = if ($cmd -eq 'Add-MailboxPermission') { 'FullAccess' } else { 'SendAs' }
            $global:store.MbxPerm["$($p.Identity)|$($p.User)$($p.Trustee)|$type"] = $true; return & $ok @()
        }
        { $_ -in 'Remove-MailboxPermission', 'Remove-RecipientPermission' } {
            $type = if ($cmd -eq 'Remove-MailboxPermission') { 'FullAccess' } else { 'SendAs' }
            $k = "$($p.Identity)|$($p.User)$($p.Trustee)|$type"
            if (-not $global:store.MbxPerm.ContainsKey($k)) { return & $err "Can't remove the access control entry on the object because the ACE isn't present." }
            $global:store.MbxPerm.Remove($k); return & $ok @()
        }
        'Get-MailboxPermission' {
            if (-not $p.User) {
                return & $ok @($global:store.MbxPerm.Keys | Where-Object { $_ -like "$($p.Identity)|*|FullAccess" } | ForEach-Object { $u = ($_ -split '\|')[1]; [pscustomobject]@{ User = ($global:store.Users | Where-Object ExternalDirectoryObjectId -eq $u).UserPrincipalName; AccessRights = @('FullAccess'); Deny = 'False'; IsInherited = 'False' } }) + @([pscustomobject]@{ User = 'NT AUTHORITY\SELF'; AccessRights = @('FullAccess'); Deny = 'False'; IsInherited = 'False' })
            }
            if ($global:store.MbxPerm.ContainsKey("$($p.Identity)|$($p.User)|FullAccess")) { return & $ok ([pscustomobject]@{ User = $p.User; AccessRights = 'FullAccess'; Deny = 'False'; IsInherited = 'False' }) }
            return & $ok @()
        }
        'Get-RecipientPermission' {
            if (-not $p.Trustee) {
                return & $ok @($global:store.MbxPerm.Keys | Where-Object { $_ -like "$($p.Identity)|*|SendAs" } | ForEach-Object { $u = ($_ -split '\|')[1]; [pscustomobject]@{ Trustee = ($global:store.Users | Where-Object ExternalDirectoryObjectId -eq $u).UserPrincipalName; AccessRights = @('SendAs'); AccessControlType = 'Allow'; IsInherited = 'False' } })
            }
            if ($global:store.MbxPerm.ContainsKey("$($p.Identity)|$($p.Trustee)|SendAs")) { return & $ok ([pscustomobject]@{ Trustee = $p.Trustee; AccessRights = 'SendAs'; AccessControlType = 'Allow'; IsInherited = 'False' }) }
            return & $ok @()
        }
        'Set-DistributionGroup' {
            if ($global:store.SetNotFoundFirst -gt 0) { $global:store.SetNotFoundFirst--; return & $err "The operation couldn't be performed because object '$($p.Identity)' couldn't be found." }
            $list = if ($cmd -eq 'Set-Mailbox') { $global:store.Mailboxes } else { $global:store.Groups }
            $o = $list | Where-Object { $_.PrimarySmtpAddress -eq $p.Identity }
            if (-not $o) { return & $err "object '$($p.Identity)' couldn't be found." }
            foreach ($k in $p.Keys) { if ($k -like 'CustomAttribute*') { $o.$k = $p[$k] } }
            return & $ok @()
        }
        'Add-DistributionGroupMember' {
            $m = $global:store.Members[$p.Identity]; if (-not $m) { $m = [System.Collections.Generic.List[string]]::new(); $global:store.Members[$p.Identity] = $m }
            if ($m -contains $p.Member) { return & $err "The recipient $($p.Member) is already a member of the group $($p.Identity)." }
            $m.Add($p.Member); return & $ok @()
        }
        'Remove-DistributionGroupMember' {
            $m = $global:store.Members[$p.Identity]
            if (-not $m -or $m -notcontains $p.Member) { return & $err "The recipient $($p.Member) isn't a member of the group $($p.Identity)." }
            [void]$m.Remove($p.Member); return & $ok @()
        }
        'Get-DistributionGroupMember' { return & $ok @($global:store.Members[$p.Identity] | ForEach-Object { [pscustomobject]@{ ExternalDirectoryObjectId = $_; Guid = $_; RecipientTypeDetails = 'UserMailbox' } }) }
        default { return & $ok @() }
    }
}

$results = [System.Collections.Generic.List[object]]::new()
function Assert-Mock([string]$Name, [bool]$Condition, [string]$Detail = '') {
    $results.Add([pscustomobject]@{ Name = $Name; Pass = $Condition })
    Write-Host ("{0} {1} {2}" -f $(if ($Condition) { 'PASS' } else { 'FAIL' }), $Name, $Detail) -ForegroundColor $(if ($Condition) { 'Green' } else { 'Red' })
}

function Invoke-Script([string]$Relative, [hashtable]$Context, [object[]]$SourceData) {
    $global:actionContext = [pscustomobject]$Context
    $global:outputContext = [pscustomobject]@{ Success = $false; AuditLogs = [System.Collections.Generic.List[object]]::new(); SubPermissions = [System.Collections.Generic.List[object]]::new(); Permissions = [System.Collections.Generic.List[object]]::new() }
    $global:resourceContext = [pscustomobject]@{ SourceData = $SourceData }
    $global:ActionContext = $global:actionContext; $global:OutputContext = $global:outputContext
    $global:PersonContext = $global:personContext
    $out = & (Join-Path $RepoPath $Relative) 3>&1 6>&1 2>&1
    [pscustomobject]@{ Output = $global:outputContext; Stream = @($out) }
}

$config = [pscustomobject]@{ TenantID = $tenant; AppId = 'app'; AppCertificateBase64String = $pfx; AppCertificatePassword = 'pw'; Organization = 'contoso.onmicrosoft.com' }
$sales = [pscustomobject]@{ ExternalId = 'D01'; DisplayName = 'Sales' }
$hr = [pscustomobject]@{ ExternalId = 'D02'; DisplayName = "Human Resources - Zuid (é)" }

#region resources
foreach ($kind in @(@{ Folder = 'exchangeGroups'; List = 'Groups'; Prefix = 'dg_'; Marker = 'HelloID Dynamic Distribution Group' }, @{ Folder = 'sharedMailboxes'; List = 'Mailboxes'; Prefix = 'smb_'; Marker = 'HelloID Dynamic Shared Mailbox' })) {
    $script = "resources/$($kind.Folder)/resources.ps1"
    New-Store
    $r = Invoke-Script $script @{ Configuration = $config; DryRun = $true } @($sales, $hr, $sales)
    Assert-Mock "$($kind.Folder) resources DryRun creates nothing" ($global:store.$($kind.List).Count -eq 0 -and $r.Output.Success)

    $r = Invoke-Script $script @{ Configuration = $config; DryRun = $false } @($sales, $hr, $sales)
    $objs = $global:store.$($kind.List)
    Assert-Mock "$($kind.Folder) resources creates 2 (unique)" ($objs.Count -eq 2 -and $r.Output.Success) "count $($objs.Count) audits: $($r.Output.AuditLogs.Message -join ' | ')"
    $o = $objs | Where-Object CustomAttribute1 -eq 'D02'
    Assert-Mock "$($kind.Folder) resources name/address/attributes" ($o.DisplayName -eq "$($kind.Prefix)Human Resources - Zuid (é)" -and $o.PrimarySmtpAddress -eq "$($kind.Prefix)Human_Resources_Zuid_e@contoso.onmicrosoft.com" -and $o.CustomAttribute2 -eq $kind.Marker) "$($o.DisplayName) $($o.PrimarySmtpAddress) $($o.CustomAttribute2)"

    $r = Invoke-Script $script @{ Configuration = $config; DryRun = $false } @($sales, $hr)
    Assert-Mock "$($kind.Folder) resources second run correlates" ($global:store.$($kind.List).Count -eq 2 -and $r.Output.Success -and $r.Output.AuditLogs.Count -eq 0)

    # Set fails 'not found' twice after create: retried
    New-Store; $global:store.SetNotFoundFirst = 2
    $r = Invoke-Script $script @{ Configuration = $config; DryRun = $false } @($sales)
    Assert-Mock "$($kind.Folder) resources retries Set on not found" ($r.Output.Success -and ($global:store.$($kind.List)[0].CustomAttribute1 -eq 'D01'))

    # Object exists on address without attribute (earlier failed Set): repaired, not created again
    New-Store
    [void](Invoke-RestMethod -Uri 'x' -Headers @{ 'X-AnchorMailbox' = "APP:SystemMailbox{x}@$tenant" } -Body ([Text.Encoding]::UTF8.GetBytes((@{ CmdletInput = @{ CmdletName = $(if ($kind.Folder -eq 'exchangeGroups') { 'New-DistributionGroup' } else { 'New-Mailbox' }); Parameters = @{ DisplayName = "$($kind.Prefix)Sales"; PrimarySmtpAddress = "$($kind.Prefix)Sales@contoso.onmicrosoft.com" } } } | ConvertTo-Json -Depth 5))))
    $r = Invoke-Script $script @{ Configuration = $config; DryRun = $false } @($sales)
    Assert-Mock "$($kind.Folder) resources repairs half-created object" ($global:store.$($kind.List).Count -eq 1 -and $global:store.$($kind.List)[0].CustomAttribute1 -eq 'D01' -and $r.Output.Success)

    # Two objects with the same correlation value: error, nothing created
    New-Store
    1..2 | ForEach-Object { $global:store.$($kind.List).Add([pscustomobject]@{ ExchangeObjectId = "$_"; ExternalDirectoryObjectId = "$_"; DisplayName = "dup$_"; PrimarySmtpAddress = "dup$_@x"; CustomAttribute1 = 'D01'; IsDirSynced = $false; RecipientTypeDetails = 'SharedMailbox' }) }
    $r = Invoke-Script $script @{ Configuration = $config; DryRun = $false } @($sales)
    Assert-Mock "$($kind.Folder) resources duplicate correlation is an error" (-not $r.Output.Success -and $global:store.$($kind.List).Count -eq 2)

    # Missing Organization
    New-Store
    $badConfig = $config.PSObject.Copy(); $badConfig.Organization = ''
    $r = Invoke-Script $script @{ Configuration = $badConfig; DryRun = $false } @($sales)
    Assert-Mock "$($kind.Folder) resources requires Organization" (-not $r.Output.Success -and ($r.Output.AuditLogs.Message -join '') -match 'Organization')
}
#endregion resources

#region subPermissions
function New-Person([string[]]$Departments, [string[]]$OutOfCondition = @()) {
    $global:personContext = [pscustomobject]@{ Person = [pscustomobject]@{ Contracts = @(
                $Departments | ForEach-Object { [pscustomobject]@{ ExternalId = "C-$_"; Department = [pscustomobject]@{ ExternalId = $_ }; Context = [pscustomobject]@{ InConditions = ($_ -notin $OutOfCondition) } } }) } }
}
function Get-Current($Output, [string]$Permission) {
    @($Output.SubPermissions | Where-Object { $_.Reference.Id -ne 'No permissions defined' } | ForEach-Object {
            [pscustomobject]@{ DisplayName = $_.DisplayName; Reference = $_.Reference } })
}

# Exchange groups
New-Store
[void](Invoke-Script 'resources/exchangeGroups/resources.ps1' @{ Configuration = $config; DryRun = $false } @($sales, $hr))
$gSales = ($global:store.Groups | Where-Object CustomAttribute1 -eq 'D01').ExchangeObjectId
$gHr = ($global:store.Groups | Where-Object CustomAttribute1 -eq 'D02').ExchangeObjectId
$script = 'permissions/exchangeGroups/subPermissions.ps1'
$base = @{ Configuration = $config; DryRun = $false; References = [pscustomobject]@{ Account = 'user-1' } }

New-Person @('D01')
$r = Invoke-Script $script ($base + @{ Operation = 'grant'; CurrentPermissions = @() }) @()
Assert-Mock 'groups subPermissions grant' ($r.Output.Success -and $global:store.Members[$gSales] -contains 'user-1' -and $r.Output.SubPermissions[0].DisplayName -eq 'Distribution Group - dg_Sales') "$($r.Output.SubPermissions.DisplayName) $($r.Output.AuditLogs.Message -join ' | ')"
$current = Get-Current $r.Output

New-Person @('D02')
$r = Invoke-Script $script ($base + @{ Operation = 'update'; CurrentPermissions = $current }) @()
Assert-Mock 'groups subPermissions department change' ($r.Output.Success -and $global:store.Members[$gSales] -notcontains 'user-1' -and $global:store.Members[$gHr] -contains 'user-1')
$current = Get-Current $r.Output

# Already member / already removed count as success
$global:store.Members[$gSales] = [System.Collections.Generic.List[string]]::new(); $global:store.Members[$gSales].Add('user-1')
New-Person @('D01', 'D02')
$r = Invoke-Script $script ($base + @{ Operation = 'update'; CurrentPermissions = $current }) @()
Assert-Mock 'groups subPermissions already member is success' ($r.Output.Success -and $r.Output.SubPermissions.Count -eq 2)
$current = Get-Current $r.Output
$global:store.Members[$gHr].Clear()
$r = Invoke-Script $script ($base + @{ Operation = 'revoke'; CurrentPermissions = $current }) @()
Assert-Mock 'groups subPermissions revoke (one already removed)' ($r.Output.Success -and $global:store.Members[$gSales] -notcontains 'user-1') "$($r.Output.AuditLogs.Message -join ' | ')"

New-Person @('D99')
$r = Invoke-Script $script ($base + @{ Operation = 'grant'; CurrentPermissions = @() }) @()
Assert-Mock 'groups subPermissions no group is an error + placeholder' (-not $r.Output.Success -and $r.Output.SubPermissions[0].DisplayName -eq 'No permissions defined')

New-Person @('D01')
$dry = $base.Clone(); $dry.DryRun = $true
$r = Invoke-Script $script ($dry + @{ Operation = 'grant'; CurrentPermissions = @() }) @()
Assert-Mock 'groups subPermissions DryRun changes nothing' ($r.Output.Success -and $global:store.Members[$gSales] -notcontains 'user-1')

# Shared mailboxes
New-Store
[void](Invoke-Script 'resources/sharedMailboxes/resources.ps1' @{ Configuration = $config; DryRun = $false } @($sales, $hr))
$mSales = ($global:store.Mailboxes | Where-Object CustomAttribute1 -eq 'D01').ExternalDirectoryObjectId
$mHr = ($global:store.Mailboxes | Where-Object CustomAttribute1 -eq 'D02').ExternalDirectoryObjectId
$script = 'permissions/sharedMailboxes/subPermissions.ps1'
foreach ($type in 'FullAccess', 'SendAs', 'SendOnBehalf') {
    $base = @{ Configuration = $config; DryRun = $false; References = [pscustomobject]@{ Account = 'user-1'; Permission = [pscustomobject]@{ Reference = $type } } }
    New-Person @('D01')
    $r = Invoke-Script $script ($base + @{ Operation = 'grant'; CurrentPermissions = @() }) @()
    Assert-Mock "smb subPermissions $type grant" ($r.Output.Success -and $global:store.MbxPerm.ContainsKey("$mSales|user-1|$type") -and $r.Output.SubPermissions[0].Reference.Permission -eq $type) "$($r.Output.SubPermissions.DisplayName) $($r.Output.AuditLogs.Message -join ' | ')"
    $current = Get-Current $r.Output
    New-Person @('D02')
    $r = Invoke-Script $script ($base + @{ Operation = 'update'; CurrentPermissions = $current }) @()
    Assert-Mock "smb subPermissions $type department change" ($r.Output.Success -and -not $global:store.MbxPerm.ContainsKey("$mSales|user-1|$type") -and $global:store.MbxPerm.ContainsKey("$mHr|user-1|$type")) "$($r.Output.AuditLogs.Message -join ' | ')"
    $current = Get-Current $r.Output
    $r = Invoke-Script $script ($base + @{ Operation = 'revoke'; CurrentPermissions = $current }) @()
    Assert-Mock "smb subPermissions $type revoke" ($r.Output.Success -and -not $global:store.MbxPerm.ContainsKey("$mHr|user-1|$type"))
}
$r = Invoke-Script $script (@{ Configuration = $config; DryRun = $false; Operation = 'grant'; CurrentPermissions = @(); References = [pscustomobject]@{ Account = 'user-1'; Permission = [pscustomobject]@{ Reference = 'Bogus' } } }) @()
Assert-Mock 'smb subPermissions unknown type is an error' (-not $r.Output.Success)
#endregion subPermissions

#region imports
# Groups: one HelloID group + one group without marker (not imported)
New-Store
[void](Invoke-Script 'resources/exchangeGroups/resources.ps1' @{ Configuration = $config; DryRun = $false } @($sales))
$gSales = $global:store.Groups[0].ExchangeObjectId
$global:store.Groups.Add([pscustomobject]@{ ExchangeObjectId = 'other'; DisplayName = 'Manual group'; PrimarySmtpAddress = 'm@x'; CustomAttribute1 = ''; CustomAttribute2 = ''; IsDirSynced = $false; RecipientTypeDetails = 'MailUniversalDistributionGroup' })
$global:store.Members[$gSales] = [System.Collections.Generic.List[string]]@('user-1'); $global:store.Members['other'] = [System.Collections.Generic.List[string]]@('user-1')
$r = Invoke-Script 'permissions/exchangeGroups/subPermissionsImport.ps1' @{ Configuration = $config; DryRun = $false } @()
$rows = @($r.Stream | Where-Object { $_ -is [hashtable] })
Assert-Mock 'groups subPermissionsImport only HelloID groups, sub permission shape' ($rows.Count -eq 1 -and $rows[0].SubPermissionReference.Id -eq $gSales -and $rows[0].AccountReferences -contains 'user-1' -and $rows[0].PermissionReference.Reference -eq 'exchangeGroups' -and $rows[0].SubPermissionDisplayName -eq 'Distribution Group - dg_Sales') "$($rows | ConvertTo-Json -Depth 4 -Compress) $(@($r.Stream | Where-Object { $_ -isnot [hashtable] }) -join ' / ') $($global:store.Calls -join ' / ')"

# Shared mailboxes: FA + SA + SOB on the HelloID mailbox, FA on a manual mailbox (not imported)
New-Store
[void](Invoke-Script 'resources/sharedMailboxes/resources.ps1' @{ Configuration = $config; DryRun = $false } @($sales))
$mSales = $global:store.Mailboxes[0].ExternalDirectoryObjectId
$global:store.Mailboxes.Add([pscustomobject]@{ ExternalDirectoryObjectId = 'manual'; DisplayName = 'Manual'; PrimarySmtpAddress = 'man@x'; CustomAttribute1 = ''; CustomAttribute2 = ''; RecipientTypeDetails = 'SharedMailbox' })
foreach ($k in "$mSales|user-1|FullAccess", "$mSales|user-1|SendAs", "$mSales|user-1|SendOnBehalf", 'manual|user-1|FullAccess') { $global:store.MbxPerm[$k] = $true }
$r = Invoke-Script 'permissions/sharedMailboxes/subPermissionsImport.ps1' @{ Configuration = $config; DryRun = $false } @()
$rows = @($r.Stream | Where-Object { $_ -is [hashtable] })
$types = @($rows | ForEach-Object { $_.SubPermissionReference.Permission } | Sort-Object)
Assert-Mock 'smb subPermissionsImport FA/SA/SOB of HelloID mailbox only' ($rows.Count -eq 3 -and ($types -join ',') -eq 'FullAccess,SendAs,SendOnBehalf' -and @($rows | Where-Object { $_.SubPermissionReference.Id -ne $mSales }).Count -eq 0 -and @($rows | Where-Object { $_.AccountReferences -notcontains 'user-1' }).Count -eq 0 -and @($rows | Where-Object { $_.PermissionReference.Reference -ne $_.SubPermissionReference.Permission }).Count -eq 0) "$($rows | ConvertTo-Json -Depth 4 -Compress)"
#endregion imports

$failed = @($results | Where-Object { -not $_.Pass }).Count
Write-Host "Result: $($results.Count - $failed)/$($results.Count) PASS" -ForegroundColor $(if ($failed) { 'Red' } else { 'Green' })
