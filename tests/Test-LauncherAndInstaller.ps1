# Test-LauncherAndInstaller.ps1
# Unit tests for:
#   1. DocConvertLauncher.cs unique GUID batch list filenames
#   2. install.ps1 copies doc-convert.ps1 next to DocConvert.exe
#   3. uninstall.ps1 and install.ps1 use -LiteralPath on registry operations
#   4. Version parity across doc-convert.ps1, DocConvert.iss, DocConvertLauncher.cs
# Run: powershell -NoProfile -ExecutionPolicy Bypass -File tests\Test-LauncherAndInstaller.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot

$passed = 0
$failed = 0
function Assert-True {
    param([bool]$Cond, [string]$Msg)
    if ($Cond) {
        Write-Host "PASS $Msg"
        $script:passed++
    } else {
        Write-Host "FAIL $Msg"
        $script:failed++
    }
}

$tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("docconv-test-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmpRoot -Force | Out-Null
try {
    # 1. Launcher compiles cleanly and generates unique GUID batch filenames
    $launcherCs = Join-Path $root 'launcher\DocConvertLauncher.cs'
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
    $testExe = Join-Path $tmpRoot 'DocConvertTest.exe'
    & $csc /nologo /target:winexe /optimize+ /r:Microsoft.CSharp.dll "/out:$testExe" $launcherCs
    Assert-True (($LASTEXITCODE -eq 0) -and (Test-Path -LiteralPath $testExe)) "DocConvertLauncher.cs compiles cleanly"

    $asm = [System.Reflection.Assembly]::Load([System.IO.File]::ReadAllBytes($testExe))
    $launcherType = $asm.GetType('DocConvertLauncher')
    $makeList = $launcherType.GetMethod('MakeListFilePath', [System.Reflection.BindingFlags]'Static,NonPublic,Public')
    Assert-True ($null -ne $makeList) "DocConvertLauncher.MakeListFilePath exists"
    if ($makeList) {
        $p1 = $makeList.Invoke($null, [object[]]@([string]$tmpRoot))
        $p2 = $makeList.Invoke($null, [object[]]@([string]$tmpRoot))
        Assert-True ($p1 -ne $p2) "Two MakeListFilePath calls produce distinct filenames"
        Assert-True ([IO.Path]::GetFileName($p1) -match '^doc_convert_[0-9a-f]{32}\.txt$') "Batch filename uses 32-hex GUID pattern"
        Assert-True ([IO.Path]::GetFileName($p1) -ne 'doc_convert_batch.txt') "Does not use colliding fixed doc_convert_batch.txt"
    }

    # 2. install.ps1 copies doc-convert.ps1 next to DocConvert.exe
    $installText = [System.IO.File]::ReadAllText((Join-Path $root 'install.ps1'))
    Assert-True ($installText -match 'Copy-Item\b[^\r\n]*\$scriptPath[^\r\n]*Split-Path[^\r\n]*\$launcherPath') "install.ps1 copies doc-convert.ps1 next to DocConvert.exe"

    # 3. uninstall.ps1 uses -LiteralPath for every Test-Path and Remove-Item (AST + runtime mock)
    $uninstallPath = Join-Path $root 'uninstall.ps1'
    $uAst = [System.Management.Automation.Language.Parser]::ParseFile($uninstallPath, [ref]$null, [ref]$null)
    $uCmds = $uAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) |
        Where-Object { $_.GetCommandName() -in @('Test-Path', 'Remove-Item') }
    Assert-True ($uCmds.Count -ge 2) "uninstall.ps1 invokes Test-Path and Remove-Item ($($uCmds.Count) calls)"
    $allLiteral = $true
    foreach ($c in $uCmds) {
        $params = @($c.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } | ForEach-Object { $_.ParameterName })
        if (($params -notcontains 'LiteralPath') -or ($params -contains 'Path')) {
            Write-Host "  BAD CALL: $($c.Extent.Text)"
            $allLiteral = $false
        }
    }
    Assert-True $allLiteral "Every Test-Path / Remove-Item in uninstall.ps1 uses -LiteralPath (never -Path)"

    $fn = $uAst.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Remove-DocConvertRegistryKeys' }, $true) | Select-Object -First 1
    Assert-True ($null -ne $fn) "Remove-DocConvertRegistryKeys exists in uninstall.ps1"
    if ($fn) {
        . ([scriptblock]::Create($fn.Extent.Text))
        $badCalls = New-Object System.Collections.Generic.List[string]
        $removedCount = & {
            function Test-Path {
                param([string]$Path, [string]$LiteralPath)
                if ($PSBoundParameters.ContainsKey('LiteralPath')) { return $true }
                $badCalls.Add("Test-Path without -LiteralPath: $Path")
                return $false
            }
            function Remove-Item {
                param([string]$Path, [string]$LiteralPath, [switch]$Recurse, [switch]$Force)
                if ($PSBoundParameters.ContainsKey('LiteralPath')) { return }
                $badCalls.Add("Remove-Item without -LiteralPath: $Path")
            }
            function Write-Host { param([Parameter(ValueFromRemainingArguments=$true)]$Rest) }
            Remove-DocConvertRegistryKeys -Extensions @('.pdf', '.docx')
        }
        Assert-True ($badCalls.Count -eq 0) "Runtime Remove-DocConvertRegistryKeys passes -LiteralPath on every key"
        Assert-True ($removedCount -eq 2) "Runtime Remove-DocConvertRegistryKeys removes all requested keys ($removedCount)"
    }

    # 4. Version parity across doc-convert.ps1, DocConvert.iss, DocConvertLauncher.cs
    $psText  = [System.IO.File]::ReadAllText((Join-Path $root 'doc-convert.ps1'))
    $issText = [System.IO.File]::ReadAllText((Join-Path $root 'installer\DocConvert.iss'))
    $csText  = [System.IO.File]::ReadAllText($launcherCs)
    $vPs  = ([regex]::Match($psText, '\$scriptVersion\s*=\s*"([^"]+)"')).Groups[1].Value
    $vIss = ([regex]::Match($issText, '#define AppVersion "([^"]+)"')).Groups[1].Value
    $vCs  = ([regex]::Match($csText, 'AssemblyVersion\("(\d+\.\d+\.\d+)\.0"\)')).Groups[1].Value
    Assert-True (($vPs -ne '') -and ($vPs -eq $vIss) -and ($vPs -eq $vCs)) "Version matches across doc-convert.ps1 ($vPs), DocConvert.iss ($vIss), DocConvertLauncher.cs ($vCs)"
} finally {
    if (Test-Path -LiteralPath $tmpRoot) {
        Remove-Item -LiteralPath $tmpRoot -Recurse -Force
    }
}

Write-Host "Summary: $passed passed, $failed failed"
if ($failed -gt 0) { exit 1 }
exit 0
