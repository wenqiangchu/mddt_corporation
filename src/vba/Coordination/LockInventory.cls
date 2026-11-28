VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LockInventory"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' SummaryConclusion values: "Safe at scan time", "Not safe", "Unknown", "RecoveryRequired"
Public SummaryConclusion As String
Public GateRecord As GateRecord
Public GateReadError As String
Public StructureLock As StructureLockRecord
Public StructureReadError As String
Public ColumnLocks As Collection
Public ColumnLocksReadError As String
Public DiagnosticReasons As Collection

Private Sub Class_Initialize()
    Set ColumnLocks = New Collection
    Set DiagnosticReasons = New Collection
End Sub
