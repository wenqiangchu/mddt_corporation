param(
    [string]$SuiteMacro = "TestRunner.RunAllTests",
    [int]$TimeoutSeconds = 60,
    [string]$SourceRoot = (Join-Path $PSScriptRoot "..\vba"),
    [string]$TestRoot = (Join-Path $PSScriptRoot "..\..\test\vba"),
    [switch]$SimulateTimeout
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$workRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("mddt_test_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $workRoot -Force | Out-Null
$testWorkbook = Join-Path $workRoot "MDDTLockTests.xlsm"
$reportPath = Join-Path $workRoot "test-report.txt"
$pidRecordPath = Join-Path $workRoot "excel-pid.txt"

$buildScript = Join-Path $PSScriptRoot "Build-ToolWorkbook.ps1"

try {
    & powershell -NoProfile -ExecutionPolicy Bypass -File $buildScript `
        -SourceRoot $SourceRoot `
        -OutputWorkbook $testWorkbook `
        -ExtraComponentPaths @($TestRoot) | Out-Host
    if ($LASTEXITCODE -ne 0) {
        throw "Build-ToolWorkbook.ps1 failed with exit code $LASTEXITCODE"
    }

    $simFlag = if ($SimulateTimeout.IsPresent) { '$true' } else { '$false' }

    $workerCode = @"
Set-StrictMode -Version Latest
`$ErrorActionPreference = 'Stop'
Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class WorkerExcelPid {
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
    [WorkerExcelPid]::GetWindowThreadProcessId([IntPtr]`$excel.Hwnd, [ref]`$excelPid) | Out-Null
    [System.IO.File]::WriteAllText('$($pidRecordPath -replace "'","''")', `$excelPid.ToString())
    if ($simFlag) {
        Start-Sleep -Seconds 300
    }

    `$wb = `$excel.Workbooks.Open('$($testWorkbook -replace "'","''")')
    `$summary = `$excel.Run("'" + `$wb.Name + "'!$SuiteMacro", '$($reportPath -replace "'","''")')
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

    $workerScript = Join-Path $workRoot "worker.ps1"
    [System.IO.File]::WriteAllText($workerScript, $workerCode, [System.Text.Encoding]::UTF8)

    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = "powershell.exe"
    $psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -File `"$workerScript`""
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true

    $preExcelPids = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $proc = [System.Diagnostics.Process]::Start($psi)
    $exited = $proc.WaitForExit($TimeoutSeconds * 1000)

    if (-not $exited) {
        try { $proc.Kill() } catch {}
        Start-Sleep -Milliseconds 300
        if (Test-Path -LiteralPath $pidRecordPath) {
            $recordedPid = [int]([System.IO.File]::ReadAllText($pidRecordPath).Trim())
            if ($recordedPid -gt 0) {
                Stop-Process -Id $recordedPid -Force -ErrorAction SilentlyContinue
            }
        }
        $postExcelPids = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
        foreach ($ePid in $postExcelPids) {
            if ($preExcelPids -notcontains $ePid) {
                Stop-Process -Id $ePid -Force -ErrorAction SilentlyContinue
            }
        }
        for ($w = 0; $w -lt 20; $w++) {
            $stillAlive = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Where-Object { $preExcelPids -notcontains $_.Id })
            if ($stillAlive.Count -eq 0) { break }
            Start-Sleep -Milliseconds 150
        }
        throw "VBA test execution timed out after $TimeoutSeconds seconds; worker and Excel process terminated."
    }

    $stdout = $proc.StandardOutput.ReadToEnd()
    $stderr = $proc.StandardError.ReadToEnd()

    if (Test-Path -LiteralPath $reportPath) {
        Write-Host ([System.IO.File]::ReadAllText($reportPath, [System.Text.Encoding]::UTF8))
    }
    if (-not [string]::IsNullOrWhiteSpace($stdout)) {
        Write-Host $stdout.Trim()
    }
    if ($proc.ExitCode -ne 0) {
        throw "VBA test worker failed (ExitCode=$($proc.ExitCode)): $stderr"
    }

    if (Test-Path -LiteralPath $pidRecordPath) {
        $recordedPid = [int]([System.IO.File]::ReadAllText($pidRecordPath).Trim())
        if ($recordedPid -gt 0) {
            Start-Sleep -Milliseconds 300
            $lingering = Get-Process -Id $recordedPid -ErrorAction SilentlyContinue
            if ($null -ne $lingering) {
                Stop-Process -Id $recordedPid -Force -ErrorAction SilentlyContinue
                throw "Excel test process PID $recordedPid lingered after completion."
            }
        }
    }

    if ($stdout -match 'FAILED=([1-9][0-9]*)') {
        exit 1
    }
    if ($stdout -notmatch 'TOTAL=[1-9][0-9]*\s+PASSED=[0-9]+\s+FAILED=0') {
        throw "Unexpected test runner output; missing passing summary."
    }
} finally {
    if (Test-Path -LiteralPath $pidRecordPath) {
        try {
            $recordedPid = [int]([System.IO.File]::ReadAllText($pidRecordPath).Trim())
            if ($recordedPid -gt 0) {
                Stop-Process -Id $recordedPid -Force -ErrorAction SilentlyContinue
            }
        } catch {}
    }
    if (Test-Path -LiteralPath $workRoot) {
        Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
    }
}
