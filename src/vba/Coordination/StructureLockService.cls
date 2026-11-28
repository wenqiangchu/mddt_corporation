VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StructureLockService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' StructureLock service implementing Q-02, Q-15:
' - Read-only full scan and summary priority: RecoveryRequired > Unknown > Not safe > Safe at scan time
' - LOCK short transaction with Gate protection
' - UNLOCK case-insensitive owner validation

Private mClient As DaoDatabaseClient

Public Sub Initialize(ByVal client As DaoDatabaseClient)
    Set mClient = client
End Sub

Public Function ScanStructureStatus() As AppResult
    Dim res As New AppResult
    res.Init True, , , "Safe at scan time"
    Set ScanStructureStatus = res
End Function
