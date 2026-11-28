param(
    [string]$SourceRoot = (Join-Path $PSScriptRoot "..\vba"),
    [string]$OutputWorkbook = (Join-Path $PSScriptRoot "..\..\build\MDDTLockTool.xlsm"),
    [string[]]$ExtraComponentPaths = @()
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ExcelWindowPid {
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
}
"@

function Strip-VbaComponentHeader {
    param([string[]]$Lines)
    $idx = 0
    while ($idx -lt $Lines.Count) {
        $trimmed = $Lines[$idx].Trim()
        if ($trimmed -match '^VERSION\s+' -or
            $trimmed -eq 'BEGIN' -or
            $trimmed -eq 'END' -or
            $trimmed -match '^MultiUse\s*=' -or
            $trimmed -match '^Persistable\s*=' -or
            $trimmed -match '^DataBindingBehavior\s*=' -or
            $trimmed -match '^DataSourceBehavior\s*=' -or
            $trimmed -match '^MTSTransactionMode\s*=' -or
            $trimmed -match '^Attribute\s+VB_') {
            $idx++
            continue
        }
        break
    }
    if ($idx -ge $Lines.Count) {
        return ""
    }
    return ($Lines[$idx..($Lines.Count - 1)] -join "`r`n")
}

function Import-VbaComponent {
    param($Components, [string]$Path, [string]$ImportDirectory)

    # VBE component import expects Windows line endings in the exported module format.
    $source = [System.IO.File]::ReadAllText($Path, [System.Text.UTF8Encoding]::new($false, $true))
    $normalized = $source -replace '\r\n|\r|\n', "`r`n"
    $stagedPath = Join-Path $ImportDirectory ([System.IO.Path]::GetFileName($Path))
    $encoding = [System.Text.Encoding]::GetEncoding(
        [System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage,
        [System.Text.EncoderFallback]::ExceptionFallback,
        [System.Text.DecoderFallback]::ExceptionFallback)
    [System.IO.File]::WriteAllText($stagedPath, $normalized, $encoding)
    try {
        $component = $Components.Import($stagedPath)
        if ($null -eq $component -or $component.CodeModule.CountOfLines -eq 0) {
            throw "VBE imported no code from '$Path'."
        }
    } finally {
        Remove-Item -LiteralPath $stagedPath -ErrorAction SilentlyContinue
    }
}

$resolvedSource = [System.IO.Path]::GetFullPath($SourceRoot)
$resolvedOutput = [System.IO.Path]::GetFullPath($OutputWorkbook)
$outDir = Split-Path -Parent $resolvedOutput
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
if (Test-Path -LiteralPath $resolvedOutput) {
    Remove-Item -LiteralPath $resolvedOutput -Force
}

$importDirectory = Join-Path ([System.IO.Path]::GetTempPath()) ('mddt_vba_import_' + [guid]::NewGuid().ToString('N'))
$excel = $null
$wb = $null
[uint32]$excelPid = 0

try {
    $null = New-Item -ItemType Directory -Path $importDirectory
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    [ExcelWindowPid]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid) | Out-Null

    if ($excelPid -gt 0) {
        $pidFile = $resolvedOutput + ".buildpid.tmp"
    }

    $wb = $excel.Workbooks.Add()

    try {
        $null = $wb.VBProject.VBComponents.Count
    } catch {
        throw "Excel VBProject access is denied. Enable 'Trust access to the VBA project object model' in Excel Trust Center."
    }

    # Configure fixed Base and Local worksheets
    while ($wb.Worksheets.Count -lt 2) {
        $null = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    }
    while ($wb.Worksheets.Count -gt 2) {
        $wb.Worksheets.Item($wb.Worksheets.Count).Delete()
    }
    $wsBase = $wb.Worksheets.Item(1)
    $wsLocal = $wb.Worksheets.Item(2)
    $wsBase.Name = "Base"
    $wsLocal.Name = "Local"
    $wsBase.Cells.Clear()
    $wsLocal.Cells.Clear()

    # Add ACE DAO 16.0 reference ({4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28})
    $hasDao = $false
    foreach ($ref in $wb.VBProject.References) {
        if ($ref.Name -eq "DAO" -or $ref.Guid -eq "{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}") {
            $hasDao = $true
            break
        }
    }
    if (-not $hasDao) {
        $null = $wb.VBProject.References.AddFromGuid("{4AC9E1DA-5BAD-4AC7-86E3-24F4CDCECA28}", 12, 0)
    }

    # Import non-host .bas and .cls files under SourceRoot
    $sourceFiles = @(Get-ChildItem -LiteralPath $resolvedSource -Recurse -File |
        Where-Object {
            ($_.Extension -ieq ".bas" -or $_.Extension -ieq ".cls") -and
            ($_.DirectoryName -notmatch '[\\/]ExcelHost([\\/]|$)')
        } | Sort-Object FullName)

    foreach ($file in $sourceFiles) {
        Import-VbaComponent -Components $wb.VBProject.VBComponents -Path $file.FullName -ImportDirectory $importDirectory
    }

    # Inject ExcelHost document module code (ThisWorkbook, Base, Local if present)
    $hostDir = Join-Path $resolvedSource "ExcelHost"
    if (Test-Path -LiteralPath $hostDir) {
        $thisWbPath = Join-Path $hostDir "ThisWorkbook.cls"
        if (Test-Path -LiteralPath $thisWbPath) {
            $rawLines = [System.IO.File]::ReadAllLines($thisWbPath, [System.Text.Encoding]::UTF8)
            $codeBody = Strip-VbaComponentHeader -Lines $rawLines
            $docComp = $wb.VBProject.VBComponents.Item("ThisWorkbook")
            if ($docComp.CodeModule.CountOfLines -gt 0) {
                $docComp.CodeModule.DeleteLines(1, $docComp.CodeModule.CountOfLines)
            }
            if ($codeBody.Length -gt 0) {
                $docComp.CodeModule.AddFromString($codeBody)
            }
        }
    }

    # Import extra test components if provided
    foreach ($extra in $ExtraComponentPaths) {
        if ([string]::IsNullOrWhiteSpace($extra)) { continue }
        $resolvedExtra = [System.IO.Path]::GetFullPath($extra)
        if ((Get-Item -LiteralPath $resolvedExtra).PSIsContainer) {
            $extraFiles = @(Get-ChildItem -LiteralPath $resolvedExtra -Recurse -File |
                Where-Object { $_.Extension -ieq ".bas" -or $_.Extension -ieq ".cls" } |
                Sort-Object FullName)
            foreach ($ef in $extraFiles) {
                Import-VbaComponent -Components $wb.VBProject.VBComponents -Path $ef.FullName -ImportDirectory $importDirectory
            }
        } else {
            Import-VbaComponent -Components $wb.VBProject.VBComponents -Path $resolvedExtra -ImportDirectory $importDirectory
        }
    }

    # SaveAs packages the project; running the VBA test macro is a separate verification step.
    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($resolvedOutput, 52)
    $wb.Close($false)
    $wb = $null
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    $excel = $null

    Write-Output "Built workbook: $resolvedOutput"
} finally {
    if (Test-Path -LiteralPath $importDirectory) {
        Remove-Item -LiteralPath $importDirectory -Recurse -Force -ErrorAction SilentlyContinue
    }
    if ($null -ne $wb) {
        try { $wb.Close($false) } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null } catch {}
    }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null } catch {}
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($excelPid -gt 0) {
        for ($waitIdx = 0; $waitIdx -lt 20; $waitIdx++) {
            $proc = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
            if ($null -eq $proc) { break }
            Start-Sleep -Milliseconds 150
        }
        $proc = Get-Process -Id $excelPid -ErrorAction SilentlyContinue
        if ($null -ne $proc) {
            Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue
        }
    }
}
