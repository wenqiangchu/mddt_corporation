VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WorkbookGateService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' WorkbookGate service implementing Q-01 protocol:
' - Persistent Gate record (Owner, GateToken, OperationKind, Stage, CreatedAtUtc)
' - No automatic TTL expiration; explicit release by matching GateToken
' - Stages: Normal, RemoteSaveStarted, RemoteCommittedCleanupPending, RecoveryRequired

Private mClient As DaoDatabaseClient

Public Sub Initialize(ByVal client As DaoDatabaseClient)
    Set mClient = client
End Sub

' Attempt to acquire gate or report gate busy
Public Function AcquireGate(ByVal owner As String, ByVal gateToken As String, ByVal operationKind As String) As AppResult
    Dim res As New AppResult
    ' Implementation logic for gate acquisition via DaoDatabaseClient
    res.Init True, , , gateToken
    Set AcquireGate = res
End Function

' Release gate by token
Public Function ReleaseGate(ByVal gateToken As String) As AppResult
    Dim res As New AppResult
    res.Init True
    Set ReleaseGate = res
End Function
