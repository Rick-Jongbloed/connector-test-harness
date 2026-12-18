# HelloID connector test harness (work in progress)

Test harness for HelloID PowerShell V2 connectors. Currently used for
[HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online](https://github.com/Rick-Jongbloed/HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online)
and the module-based [HelloID-Conn-Prov-Target-ExchangeOnline](https://github.com/Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline).
The connector repo is a separate clone; point the scripts to it with `-RepoPath`.
It runs the real connector scripts **unchanged**, with a simulated HelloID context (`$actionContext`, `$outputContext`,
`$personContext`, same shape as `test/debugStart.ps1` in the HelloID V2 template), against mocks and against a live test tenant.

> The plan is to turn this into a universal harness (generic core + small connector adapter)
> for all HelloID PowerShell V2 connectors, targets and sources.

## Setup
1. Copy `actionContext.example.json` to `actionContext.json` and fill in the configuration of the **test** tenant.
2. Copy `testinput.example.json` to `testinput.json` and fill in your test users, shared mailboxes and groups
   (`Invoke-LiveTest.ps1 -Mode Discover` helps to find the ids).
3. Pass the repo path with `-RepoPath` where a script asks for it (several defaults still point to a local path).

`actionContext.json`, `testinput.json`, `outputContext.json` and `results/` are in `.gitignore`: never commit them.

## Main scripts
| Script | What |
| --- | --- |
| `Start-FullTest.ps1` | Runs everything in order with one summary: syntax, mocks, live read-only, live changes. `-LiveShell pwsh\|powershell\|both`, `-Only PS7:11,PS5.1:5`, `-SkipMocks`, `-Pull` |
| `Test-ScriptSyntax.ps1` | Parse errors, unassigned `Invoke-RestMethod`/`Invoke-WebRequest`, .NET types blocked by HelloID |
| `Test-PS51Compat.ps1` | Static Windows PowerShell 5.1 checks |
| `Test-HelloIDTypes.ps1` | Checks which .NET types HelloID allows |
| `EntraTestCommon.ps1` | Shared live functions: `Invoke-ConnectorScript`, logging PASS/FAIL/SKIP/NOPERM, waits |
| `Invoke-MockSuite.ps1`, `Invoke-EntraMockSuite.ps1`, `Invoke-MockPortSuite.ps1` | Mock suites with expected outcomes |
| `Invoke-LiveTest.ps1` | Exchange live modes: `Discover`, `Import`, `Functional`, `Bulk` |
| `Test-EntraLive.ps1`, `Test-EntraLiveFull.ps1`, `Test-EntraLifecycle.ps1` | Entra live tests (read-only, full, lifecycle with own test objects) |
| `Test-ExO*.ps1` | Exchange live checks (changes, mailbox settings, paging, port, module-based connector) |
| `New-TestSharedMailboxes.ps1`, `New-TestDistributionGroups.ps1` | Create test objects |

Output goes to `results/<time>_<name>/` (`summary.log`, `transcript.log`, results).

## Rules
- Only against a test tenant, never a customer's production.
- Tests create their own objects and only remove those.
- Every change is checked independently (import / read call), with a wait-and-retry until a deadline.
