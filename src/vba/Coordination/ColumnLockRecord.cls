VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ColumnLockRecord"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public SheetName As String
Public StudyName As String
Public Username As String
Public Token As String
Public LeaseStartedAtUtc As Date
Public LeaseStartedAtIso As String
Public LeaseExpiresAtUtc As Date
Public LeaseExpiresAtIso As String
Public BatchColumns As String
Public IsCorrupt As Boolean
Public CorruptReason As String

Public Function Clone() As ColumnLockRecord
    Dim c As New ColumnLockRecord
    c.SheetName = SheetName
    c.StudyName = StudyName
    c.Username = Username
    c.Token = Token
    c.LeaseStartedAtUtc = LeaseStartedAtUtc
    c.LeaseStartedAtIso = LeaseStartedAtIso
    c.LeaseExpiresAtUtc = LeaseExpiresAtUtc
    c.LeaseExpiresAtIso = LeaseExpiresAtIso
    c.BatchColumns = BatchColumns
    c.IsCorrupt = IsCorrupt
    c.CorruptReason = CorruptReason
    Set Clone = c
End Function
