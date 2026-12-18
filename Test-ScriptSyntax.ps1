<#
.SYNOPSIS
    Static checks on the connector scripts: PowerShell parse errors, and (like the ConnectorGenerator extension)
    Invoke-RestMethod / Invoke-WebRequest calls whose output is not assigned, which would end up in the HelloID output stream,
    and .NET types that HelloID may block ("Script blocked: .NET type(s) ... is not supported"): every type used in the
    scripts must be on $allowedTypes (the types the upstream connector already uses in HelloID).
    Also statements that end the whole script run (return outside a function, exit, break/continue outside a loop):
    HelloID runs the script inside its own wrapper, so they also end the part that reads $outputContext afterwards,
    and the action fails even with Success = $true.
    Output is written to .\results\<timestamp>_Syntax\syntax.log.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',

    [string[]]$Folders = @('.')
)

# Types that the upstream connector (v2.7.1) uses and that run in HelloID. Add a type only when it is proven to work there.
$allowedTypes = @(
    'array', 'bool', 'datetime', 'guid', 'hashtable', 'int', 'object', 'ordered', 'pscustomobject', 'ref', 'string', 'void',
    'math', 'system.math', 'text.encoding', 'system.text.encoding', 'system.convert', 'system.array', 'system.collections.arraylist',
    'system.collections.generic.list[object]', 'system.collections.generic.list[string]', 'system.collections.generic.dictionary[string,string]',
    'system.globalization.cultureinfo',
    'system.io.streamreader', 'system.net.securityprotocoltype', 'system.net.servicepointmanager',
    'system.security.cryptography.rsacryptoserviceprovider', 'system.security.cryptography.sha256',
    'system.security.cryptography.x509certificates.x509certificate2', 'system.security.cryptography.x509certificates.x509keystorageflags',
    # Not blocked by HelloID in the type test of 18-11-2026 (Test-HelloIDTypes.ps1)
    'double', 'int[]', 'byte[]', 'char', 'regex', 'uri', 'system.uri', 'system.object', 'system.management.automation.errorrecord',
    'system.collections.generic.list[int]', 'system.collections.generic.hashset[string]', 'system.collections.generic.dictionary[string,object]',
    'system.text.stringbuilder', 'system.net.webutility', 'system.web.httputility',
    # Not blocked in the type test of 26-11-2026 (run 3, 26 OK)
    'system.collections.ilist', 'system.collections.idictionary', 'system.security.cryptography.hashalgorithmname',
    'system.security.cryptography.rsasignaturepadding', 'system.security.cryptography.x509certificates.rsacertificateextensions'
)
# Blocked by HelloID in the same test: TaskCanceledException, TimeoutException, HttpResponseException, HttpRequestException,
# OperationCanceledException, decimal, timespan, datetimeoffset, System.Diagnostics.Stopwatch.
# Blocked in the test of 26-11-2026: System.StringComparison (use -like instead of StartsWith with a comparison type).

$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_Syntax"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'syntax.log'
$problems = 0

function Write-Line([string]$Text, [string]$Color = 'Gray') {
    Write-Host $Text -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $Text
}

foreach ($folder in $Folders) {
    foreach ($file in Get-ChildItem -LiteralPath (Join-Path $RepoPath $folder) -Filter '*.ps1' -Recurse) {
        $tokens = $null
        $parseErrors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$parseErrors)
        $relative = $file.FullName.Substring((Resolve-Path -LiteralPath $RepoPath).Path.Length).TrimStart('\', '/')

        foreach ($parseError in @($parseErrors)) {
            $problems++
            Write-Line "PARSE  $($relative):$($parseError.Extent.StartLineNumber): $($parseError.Message)" 'Red'
        }

        # Unassigned Invoke-RestMethod / Invoke-WebRequest: the command is a whole statement on its own
        $unassigned = $ast.FindAll({
                param($node)
                $node -is [System.Management.Automation.Language.CommandAst] -and
                $node.GetCommandName() -in @('Invoke-RestMethod', 'Invoke-WebRequest') -and
                $node.Parent -is [System.Management.Automation.Language.PipelineAst] -and
                $node.Parent.PipelineElements.Count -eq 1 -and
                ($node.Parent.Parent -is [System.Management.Automation.Language.NamedBlockAst] -or $node.Parent.Parent -is [System.Management.Automation.Language.StatementBlockAst])
            }, $true)
        foreach ($node in $unassigned) {
            $problems++
            Write-Line "OUTPUT $($relative):$($node.Extent.StartLineNumber): '$($node.GetCommandName())' is not assigned; its output ends up in the output stream" 'Yellow'
        }

        # .NET types (type literals, casts and constraints; attributes such as [CmdletBinding()] are not types)
        $typeNodes = $ast.FindAll({
                param($node)
                $node -is [System.Management.Automation.Language.TypeExpressionAst] -or $node -is [System.Management.Automation.Language.TypeConstraintAst]
            }, $true)
        $blockedTypes = @($typeNodes | Where-Object { $_.TypeName.FullName.ToLower() -notin $allowedTypes })
        foreach ($node in $blockedTypes) {
            $problems++
            Write-Line "TYPE   $($relative):$($node.Extent.StartLineNumber): [$($node.TypeName.FullName)] is not on the list of types that HelloID allows" 'Red'
        }

        # return/exit/break/continue that end the whole script run (see the synopsis)
        $exitNodes = @($ast.FindAll({
                    param($node)
                    $node -is [System.Management.Automation.Language.ReturnStatementAst] -or $node -is [System.Management.Automation.Language.ExitStatementAst] -or
                    $node -is [System.Management.Automation.Language.BreakStatementAst] -or $node -is [System.Management.Automation.Language.ContinueStatementAst]
                }, $true) | Where-Object {
                $node = $_
                if ($node -is [System.Management.Automation.Language.ExitStatementAst]) { return $true }
                for ($parent = $node.Parent; $parent; $parent = $parent.Parent) {
                    $isScope = $parent -is [System.Management.Automation.Language.FunctionDefinitionAst] -or $parent -is [System.Management.Automation.Language.ScriptBlockExpressionAst]
                    if ($node -is [System.Management.Automation.Language.ReturnStatementAst]) { if ($isScope) { return $false } }
                    else {
                        # break/continue only stay inside the script within their own loop or switch
                        if ($parent -is [System.Management.Automation.Language.LoopStatementAst] -or $parent -is [System.Management.Automation.Language.SwitchStatementAst]) { return $false }
                        if ($isScope) { return $true }
                    }
                }
                $true
            })
        foreach ($node in $exitNodes) {
            $problems++
            Write-Line "EXIT   $($relative):$($node.Extent.StartLineNumber): '$($node.Extent.Text)' ends the whole script; HelloID then does not read the outputContext" 'Red'
        }

        if (@($parseErrors).Count -eq 0 -and @($unassigned).Count -eq 0 -and $blockedTypes.Count -eq 0 -and $exitNodes.Count -eq 0) {
            Write-Line "OK     $relative" 'Green'
        }
    }
}

Write-Line ''
Write-Line "$problems problem(s). Log: $logPath" $(if ($problems) { 'Red' } else { 'Green' })
if ($problems) { exit 1 }
