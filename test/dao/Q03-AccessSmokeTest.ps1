param(
    [string]$TemplatePath = (Join-Path $PSScriptRoot "..\..\assets\templates\mddtlock.accdb"),
    [int]$TimeoutSeconds = 60
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$resolvedTpl = [System.IO.Path]::GetFullPath($TemplatePath)
if (-not (Test-Path -LiteralPath $resolvedTpl)) {
    throw "Blank Access template not found: '$resolvedTpl'. Run src/build/New-AccessTemplate.ps1 first."
}

$workRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("mddt_q03_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $workRoot -Force | Out-Null

$tempDb = Join-Path $workRoot "mddtlock_test_copy.accdb"
$testWb = Join-Path $workRoot "Q03SmokeTest.xlsm"
$reportPath = Join-Path $workRoot "q03-report.txt"
$pidRecordPath = Join-Path $workRoot "excel-pid.txt"

$buildScript = Join-Path $PSScriptRoot "..\..\src\build\Build-ToolWorkbook.ps1"
$srcRoot = Join-Path $PSScriptRoot "..\..\src\vba"
$testRoot = Join-Path $PSScriptRoot "..\vba"

try {
    Copy-Item -LiteralPath $resolvedTpl -Destination $tempDb -Force

    & powershell -NoProfile -ExecutionPolicy Bypass -File $buildScript `
        -SourceRoot $srcRoot `
        -OutputWorkbook $testWb `
        -ExtraComponentPaths @($testRoot) | Out-Host
    if ($LASTEXITCODE -ne 0) {
        throw "Build-ToolWorkbook.ps1 failed for Q-03 smoke test."
    }

    $workerCode = @"
Set-StrictMode -Version Latest
`$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class Q03ExcelPid {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
}
'@
`$excel = `$null
`$wb = `$null
[uint32]`$excelPid = 0
try {
    `$excel = New-Object -ComObject Excel.Application
    `$excel.Visible = `$false
    `$excel.DisplayAlerts = `$false
    `$excel.AutomationSecurity = 1
    [Q03ExcelPid]::GetWindowThreadProcessId([IntPtr]`$excel.Hwnd, [ref]`$excelPid) | Out-Null
    [System.IO.File]::WriteAllText('$($pidRecordPath -replace "'","''")', `$excelPid.ToString())

    `$wb = `$excel.Workbooks.Open('$($testWb -replace "'","''")')
    `$summary = `$excel.Run("'" + `$wb.Name + "'!TestRunner.RunQ03RealDaoSmoke", '$($tempDb -replace "'","''")', '$($reportPath -replace "'","''")')
    Write-Output `$summary
    `$wb.Saved = `$true
    `$wb.Close(`$false)
    `$wb = `$null
} finally {
    if (`$null -ne `$wb) {
        try { `$wb.Saved = `$true; `$wb.Close(`$false) } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject(`$wb) | Out-Null } catch {}
    }
    if (`$null -ne `$excel) {
        try { `$excel.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject(`$excel) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (`$excelPid -gt 0) {
        Start-Sleep -Milliseconds 300
        `$p = Get-Process -Id `$excelPid -ErrorAction SilentlyContinue
        if (`$null -ne `$p) { Stop-Process -Id `$excelPid -Force -ErrorAction SilentlyContinue }
    }
}
"@
    $workerPath = Join-Path $workRoot "q03_worker.ps1"
    [System.IO.File]::WriteAllText($workerPath, $workerCode, [System.Text.Encoding]::UTF8)

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = "powershell.exe"
    $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$workerPath`""
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true

    $proc = [System.Diagnostics.Process]::Start($psi)
    $exited = $proc.WaitForExit($TimeoutSeconds * 1000)
    if (-not $exited) {
        try { $proc.Kill() } catch {}
        if (Test-Path -LiteralPath $pidRecordPath) {
            $recordedPid = [int]([System.IO.File]::ReadAllText($pidRecordPath).Trim())
            if ($recordedPid -gt 0) { Stop-Process -Id $recordedPid -Force -ErrorAction SilentlyContinue }
        }
        throw "Q-03 DAO smoke test timed out after $TimeoutSeconds seconds."
    }

    $stdout = $proc.StandardOutput.ReadToEnd()
    $stderr = $proc.StandardError.ReadToEnd()
    if (Test-Path -LiteralPath $reportPath) {
        Write-Host ([System.IO.File]::ReadAllText($reportPath, [System.Text.Encoding]::UTF8))
    }
    if (-not [string]::IsNullOrWhiteSpace($stdout)) { Write-Host $stdout.Trim() }
    if ($proc.ExitCode -ne 0) {
        throw "Q-03 DAO smoke worker failed (ExitCode=$($proc.ExitCode)): $stderr"
    }
    if ($stdout -match 'FAILED=([1-9][0-9]*)' -or $stdout -notmatch 'TOTAL=[1-9][0-9]*\s+PASSED=[0-9]+\s+FAILED=0') {
        exit 1
    }
} finally {
    if (Test-Path -LiteralPath $pidRecordPath) {
        try {
            $recordedPid = [int]([System.IO.File]::ReadAllText($pidRecordPath).Trim())
            if ($recordedPid -gt 0) { Stop-Process -Id $recordedPid -Force -ErrorAction SilentlyContinue }
        } catch {}
    }
    if (Test-Path -LiteralPath $workRoot) {
        Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
