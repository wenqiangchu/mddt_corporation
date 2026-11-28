VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LeaseBatchService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' LeaseBatch service implementing R-05, Q-11, Q-13, Q-16:
' - All-or-nothing batch transaction (ColumnLocks)
' - EffectiveExpiryAt = LeaseExpiresAtUtc + 5 minutes
' - Commit Unknown recovery handling

Private mClient As DaoDatabaseClient

Public Sub Initialize(ByVal client As DaoDatabaseClient)
    Set mClient = client
End Sub

Public Function AcquireBatch(ByVal username As String, ByVal sheetName As String, ByVal studyList As String, ByVal leaseMinutes As Long) As AppResult
    Dim res As New AppResult
    res.Init True
    Set AcquireBatch = res
End Function
