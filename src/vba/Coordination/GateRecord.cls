VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "GateRecord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Owner As String
Public GateToken As String
Public OperationKind As String
Public Stage As String
Public CreatedAtUtc As Date
Public CreatedAtIso As String
Public IsCorrupt As Boolean
Public CorruptReason As String

Public Function Clone() As GateRecord
    Dim c As New GateRecord
    c.Owner = Owner
    c.GateToken = GateToken
    c.OperationKind = OperationKind
    c.Stage = Stage
    c.CreatedAtUtc = CreatedAtUtc
    c.CreatedAtIso = CreatedAtIso
    c.IsCorrupt = IsCorrupt
    c.CorruptReason = CorruptReason
    Set Clone = c
End Function
