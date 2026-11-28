VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "StructureLockRecord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Username As String
Public LeaseStartedAtUtc As Date
Public LeaseStartedAtIso As String
Public LeaseExpiresAtUtc As Date
Public LeaseExpiresAtIso As String
Public IsCorrupt As Boolean
Public CorruptReason As String

Public Function Clone() As StructureLockRecord
    Dim c As New StructureLockRecord
    c.Username = Username
    c.LeaseStartedAtUtc = LeaseStartedAtUtc
    c.LeaseStartedAtIso = LeaseStartedAtIso
    c.LeaseExpiresAtUtc = LeaseExpiresAtUtc
    c.LeaseExpiresAtIso = LeaseExpiresAtIso
    c.IsCorrupt = IsCorrupt
    c.CorruptReason = CorruptReason
    Set Clone = c
End Function
