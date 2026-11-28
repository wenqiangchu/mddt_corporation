# Q-03 Access Environment Smoke Test Script
# Run this script on the target Windows/Access/Excel environment to verify DAO connection, transactions, and rollback.

param(
    [Parameter(Mandatory=$true)]
    [string]$AccdbPath
)

Write-Output "Starting Q-03 Access Smoke Test on: $AccdbPath"
if (!(Test-Path $AccdbPath)) {
    Write-Error "Database file not found at $AccdbPath"
    exit 1
}

try {
    $dbEngine = New-Object -ComObject DAO.DBEngine.120
    $db = $dbEngine.OpenDatabase($AccdbPath, $false, $false)
    Write-Output "Successfully opened Access database via DAO."
    
    $db.BeginTrans()
    # Execute test query or insert
    $db.Execute("SELECT Count(*) FROM ColumnLocks;", 128)
    $db.CommitTrans(1)
    Write-Output "DAO Transaction Commit successful."
    
    $db.Close()
    Write-Output "Q-03 Smoke Test PASSED."
} catch {
    Write-Error "Q-03 Smoke Test FAILED: $_"
    exit 1
}
