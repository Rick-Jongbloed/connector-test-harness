<#
.SYNOPSIS
    Static check: finds PowerShell 7-only syntax, cmdlet parameters and .NET calls that do not work (or work differently)
    in Windows PowerShell 5.1. Runs in PowerShell 7 (no 5.1 needed). Usage:
        pwsh Test-PS51Compat.ps1 -Path <folder or file> [-Path ...]
    Output: one line per finding (file:line, rule, text). Exit code 1 when something is found.
#>
param([Parameter(Mandatory)][string[]]$Path)

# Cmdlet parameters that do not exist in Windows PowerShell 5.1
$ps7Parameters = @{
    'ConvertFrom-Json'   = @('AsHashtable', 'Depth', 'NoEnumerate')
    'ConvertTo-Json'     = @('AsArray', 'EscapeHandling', 'EnumsAsStrings')
    'Invoke-RestMethod'  = @('SkipHttpErrorCheck', 'StatusCodeVariable', 'ResponseHeadersVariable', 'SkipCertificateCheck', 'Authentication', 'Token', 'MaximumRetryCount', 'RetryIntervalSec', 'Form', 'Resume', 'SslProtocol', 'NoProxy', 'SkipHeaderValidation', 'AllowUnencryptedAuthentication', 'HttpVersion', 'ConnectionTimeoutSeconds', 'OperationTimeoutSeconds')
    'Invoke-WebRequest'  = @('SkipHttpErrorCheck', 'SkipCertificateCheck', 'Authentication', 'Token', 'MaximumRetryCount', 'RetryIntervalSec', 'Form', 'Resume', 'SslProtocol', 'NoProxy', 'SkipHeaderValidation', 'HttpVersion')
    'ForEach-Object'     = @('Parallel', 'ThrottleLimit', 'AsJob', 'TimeoutSeconds')
    'Get-Content'        = @('AsByteStream')
    'Set-Content'        = @('AsByteStream')
    'Join-Path'          = @('AdditionalChildPath')
    'Split-Path'         = @('Extension', 'LeafBase')
    'Get-Date'           = @('UnixTimeSeconds', 'AsUTC')
    'Sort-Object'        = @('Top', 'Bottom', 'Stable')
    'Select-String'      = @('Raw', 'NoEmphasis')
    'Out-String'         = @('NoNewline')
    'Measure-Object'     = @('AllStats', 'StandardDeviation')
    'Get-Random'         = @('Shuffle')
    'ConvertTo-Csv'      = @('UseQuotes', 'QuoteFields')
    'Export-Csv'         = @('UseQuotes', 'QuoteFields')
    'Select-Object'      = @('SkipIndex')
    'New-Item'           = @()
    'Start-Process'      = @('Environment')
    'Import-Module'      = @('UseWindowsPowerShell', 'SkipEditionCheck')
    'Group-Object'       = @()
    'Test-Connection'    = @('TargetName', 'TcpPort')
}
$ps7Cmdlets = @('Test-Json', 'Get-Error', 'ConvertFrom-Markdown', 'Show-Markdown', 'Get-Uptime', 'Remove-Alias', 'Start-ThreadJob', 'Join-String', 'ConvertFrom-SddlString', 'Get-SecureRandom', 'Clear-RecycleBin')
$encodingParameterCmdlets = @('Set-Content', 'Add-Content', 'Out-File', 'Export-Csv', 'Get-Content', 'Import-Csv', 'Select-String')
$ps7Encodings = @('utf8NoBOM', 'utf8BOM', 'ansi')
# .NET members that only exist in .NET Core / .NET 5+, or behave differently in .NET Framework
$dotNetPatterns = @(
    @{ Rule = 'NET-Core-only API'; Pattern = '\[Convert\]::(To|From)HexString|\[System\.Convert\]::(To|From)HexString|\.CopyWithPrivateKey\(|\[System\.Text\.Json|\[Text\.Json|RandomNumberGenerator\]::GetInt32|\[System\.Range\]|\[System\.Index\]|\[System\.Half\]|ArgumentNullException\]::ThrowIfNull|ToHashSet\(|::IsNullOrEmpty\(.*\)\s*\?\?' }
    @{ Rule = 'String.Split(string) splits on characters in 5.1'; Pattern = '\.Split\(\s*([''"])[^''"]{2,}\1\s*\)' }
    @{ Rule = 'String.Contains/StartsWith/EndsWith(char) not in .NET Framework'; Pattern = '\.(Contains|StartsWith|EndsWith)\(\s*\[char\]' }
    @{ Rule = 'String.Replace/Contains with StringComparison not in .NET Framework'; Pattern = '\.(Replace|Contains)\([^)]*StringComparison' }
    @{ Rule = 'HttpResponseException type does not exist in 5.1 (fine as text compare, not as [type])'; Pattern = '\[Microsoft\.PowerShell\.Commands\.HttpResponseException\]' }
    @{ Rule = 'Response.Headers.RetryAfter only in 7 (5.1: Headers[''Retry-After''])'; Pattern = 'Headers\.RetryAfter' }
)

$files = foreach ($p in $Path) {
    if (Test-Path -LiteralPath $p -PathType Container) { Get-ChildItem -LiteralPath $p -Recurse -Include '*.ps1', '*.psm1' -File | Where-Object { $_.FullName -notmatch '[\\/](\.git|results|_archief)[\\/]' -and $_.Name -ne 'Test-PS51Compat.ps1' } }
    else { Get-Item -LiteralPath $p }
}

$findings = [System.Collections.Generic.List[object]]::new()
function Add-Finding($File, $Line, $Rule, $Text) {
    $findings.Add([pscustomobject]@{ File = $File; Line = $Line; Rule = $Rule; Text = ("$Text" -split "`r?`n")[0].Trim() })
}

foreach ($file in $files) {
    $errors = $null; $tokens = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
    $rel = $file.FullName

    # Non-ASCII without a BOM: Windows PowerShell 5.1 reads the file as ANSI (only matters when 5.1 reads the file itself)
    $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
    $hasBom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
    if (-not $hasBom -and ($bytes | Where-Object { $_ -gt 127 } | Select-Object -First 1)) {
        $text = [System.IO.File]::ReadAllText($file.FullName)
        $lineNo = 0
        foreach ($l in ($text -split "`n")) { $lineNo++; if ($l -match '[^\x00-\x7F]') { Add-Finding $rel $lineNo 'Non-ASCII in a file without BOM (5.1 reads it as ANSI when it runs the file)' $l; break } }
    }

    # Syntax only in PowerShell 7
    $ast.FindAll({ param($n) $n.GetType().Name -in @('TernaryExpressionAst', 'PipelineChainAst') }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber "PS7 syntax: $($_.GetType().Name -replace 'Ast$')" $_.Extent.Text }
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.BinaryExpressionAst] -and "$($n.Operator)" -eq 'QuestionQuestion' }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber 'PS7 syntax: ?? operator' $_.Extent.Text }
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and "$($n.Operator)" -eq 'QuestionQuestionEquals' }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber 'PS7 syntax: ??= operator' $_.Extent.Text }
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.MemberExpressionAst] -and $n.NullConditional }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber 'PS7 syntax: ?. or ?[]' $_.Extent.Text }
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.IndexExpressionAst] -and $n.NullConditional }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber 'PS7 syntax: ?[]' $_.Extent.Text }
    # -replace with a scriptblock as substitute (PS6+)
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.BinaryExpressionAst] -and "$($n.Operator)" -match 'replace' -and $n.Right -is [System.Management.Automation.Language.ArrayLiteralAst] -and @($n.Right.Elements)[-1] -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber 'PS6+ -replace with scriptblock' $_.Extent.Text }
    # Automatic variables that do not exist in 5.1
    $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] -and $n.VariablePath.UserPath -in @('IsWindows', 'IsLinux', 'IsMacOS', 'IsCoreCLR', 'PSStyle') }, $true) | ForEach-Object { Add-Finding $rel $_.Extent.StartLineNumber 'PS6+ automatic variable' $_.Extent.Text }

    # Commands and parameters
    foreach ($cmd in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $name = $cmd.GetCommandName()
        if (-not $name) { continue }
        $name = $name -replace '^[\w\.]+\\', ''
        if ($name -in $ps7Cmdlets) { Add-Finding $rel $cmd.Extent.StartLineNumber "PS6+ cmdlet $name" $cmd.Extent.Text }
        if ($name -eq 'pwsh') { Add-Finding $rel $cmd.Extent.StartLineNumber 'Starts pwsh (PowerShell 7) explicitly' $cmd.Extent.Text }
        $params = @($cmd.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object ParameterName)
        if ($ps7Parameters.ContainsKey($name)) {
            foreach ($p in $params) { foreach ($bad in $ps7Parameters[$name]) { if ($bad -eq $p) { Add-Finding $rel $cmd.Extent.StartLineNumber "PS6+ parameter $name -$bad" $cmd.Extent.Text } } }
            if ($name -eq 'Join-Path') {
                $positional = @($cmd.CommandElements | Select-Object -Skip 1 | Where-Object { $_ -isnot [System.Management.Automation.Language.CommandParameterAst] })
                if ($positional.Count -gt 2 -and $params.Count -eq 0) { Add-Finding $rel $cmd.Extent.StartLineNumber 'PS6+ Join-Path with more than 2 parts' $cmd.Extent.Text }
            }
        }
        if ($name -in $encodingParameterCmdlets) {
            for ($i = 0; $i -lt $cmd.CommandElements.Count; $i++) {
                $el = $cmd.CommandElements[$i]
                if ($el -is [System.Management.Automation.Language.CommandParameterAst] -and $el.ParameterName -eq 'Encoding') {
                    $value = if ($el.Argument) { "$($el.Argument)" } elseif ($i + 1 -lt $cmd.CommandElements.Count) { "$($cmd.CommandElements[$i + 1])" }
                    if ($value.Trim("'`"") -in $ps7Encodings) { Add-Finding $rel $cmd.Extent.StartLineNumber "PS6+ encoding $value" $cmd.Extent.Text }
                }
            }
        }
    }

    # Splatted hashtables passed to Invoke-RestMethod with a PS7-only key
    foreach ($ht in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.HashtableAst] }, $true)) {
        foreach ($pair in $ht.KeyValuePairs) {
            $key = "$($pair.Item1)".Trim("'`"")
            if ($key -in @('SkipHttpErrorCheck', 'StatusCodeVariable', 'ResponseHeadersVariable', 'SkipCertificateCheck', 'MaximumRetryCount', 'RetryIntervalSec', 'AsHashtable')) { Add-Finding $rel $pair.Item1.Extent.StartLineNumber "PS6+ parameter in splat: $key" $pair.Item1.Extent.Text }
        }
    }

    # .NET patterns (text)
    $lineNo = 0
    foreach ($l in (Get-Content -LiteralPath $file.FullName)) {
        $lineNo++
        if ($l -match '^\s*#') { continue }
        foreach ($p in $dotNetPatterns) { if ($l -match $p.Pattern) { Add-Finding $rel $lineNo $p.Rule $l } }
    }
}

$findings | Sort-Object File, Line | ForEach-Object { "{0}:{1} | {2} | {3}" -f $_.File, $_.Line, $_.Rule, $_.Text }
Write-Host "Files: $(@($files).Count), findings: $($findings.Count)"
exit $(if ($findings.Count) { 1 } else { 0 })
