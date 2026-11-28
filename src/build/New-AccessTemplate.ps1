param(
    [string]$OutputPath = (Join-Path $PSScriptRoot "..\..\assets\templates\mddtlock.accdb"),
    [switch]$Force
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

$resolvedOut = [System.IO.Path]::GetFullPath($OutputPath)
$outDir = Split-Path -Parent $resolvedOut
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
if (Test-Path -LiteralPath $resolvedOut) {
    if (-not $Force) {
        throw "Template already exists at '$resolvedOut'. Pass -Force to regenerate."
    }
    Remove-Item -LiteralPath $resolvedOut -Force
}

$dbe = $null
$db = $null

try {
    $dbe = New-Object -ComObject DAO.DBEngine.120
    # dbLangGeneral = ";LANGID=0x0409;CP=1252;COUNTRY=0"
    $db = $dbe.CreateDatabase($resolvedOut, ";LANGID=0x0409;CP=1252;COUNTRY=0")

    $sqlColumnLocks = @(
        "CREATE TABLE ColumnLocks (",
        "SheetName TEXT(128) NOT NULL,",
        "StudyName TEXT(128) NOT NULL,",
        "Username TEXT(128) NOT NULL,",
        "Token TEXT(64) NOT NULL,",
        "LeaseStartedAtUtc TEXT(32) NOT NULL,",
        "LeaseExpiresAtUtc TEXT(32) NOT NULL,",
        "BatchColumns MEMO NOT NULL,",
        "CONSTRAINT PK_ColumnLocks PRIMARY KEY (SheetName, StudyName))"
    ) -join " "
    $db.Execute($sqlColumnLocks, 128)

    $sqlGate = @(
        "CREATE TABLE WorkbookGate (",
        "GateKey LONG CONSTRAINT PK_WorkbookGate PRIMARY KEY,",
        "Owner TEXT(128) NOT NULL,",
        "GateToken TEXT(64) NOT NULL,",
        "OperationKind TEXT(64) NOT NULL,",
        "Stage TEXT(64) NOT NULL,",
        "CreatedAtUtc TEXT(32) NOT NULL)"
    ) -join " "
    $db.Execute($sqlGate, 128)

    $sqlStructure = @(
        "CREATE TABLE StructureLocks (",
        "LockKey LONG CONSTRAINT PK_StructureLocks PRIMARY KEY,",
        "Username TEXT(128) NOT NULL,",
        "LeaseStartedAtUtc TEXT(32) NOT NULL,",
        "LeaseExpiresAtUtc TEXT(32) NOT NULL)"
    ) -join " "
    $db.Execute($sqlStructure, 128)

    $db.Close()
    $db = $null
    Write-Output "Created Access template: $resolvedOut"
} finally {
    if ($null -ne $db) {
        try { $db.Close() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($db) | Out-Null } catch {}
    }
    if ($null -ne $dbe) {
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($dbe) | Out-Null } catch {}
    }
}
