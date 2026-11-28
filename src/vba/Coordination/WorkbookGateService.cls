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

' Persistent WorkbookGate service implementing Q-01 / R-04 / R-05:
' - No TTL expiration or auto-takeover.
' - Stages: "Active", "RemoteSaveStarted", "RemoteCommittedCleanupPending", "RecoveryRequired".
' - Gate acquisition persists immediately; business update and Gate deletion share one DAO transaction.
' - Conditional release deletes ONLY when GateToken matches and record is not RecoveryRequired.

Public Function AcquireGate( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal owner As String, _
    ByVal operationKind As String, _
    Optional ByVal timeProvider As ITimeProvider = Nothing, _
    Optional ByVal explicitGateToken As String = vbNullString _
) As AppResult
    Dim res As New AppResult
    Dim openRes As AppResult
    Set openRes = OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set AcquireGate = openRes
        Exit Function
    End If

    On Error GoTo CleanupErr

    ' Read existing gate first to provide rich Busy / RecoveryRequired diagnostics without queueing.
    Dim existingRes As AppResult
    Set existingRes = session.ReadGateRecord()
    If Not existingRes.IsSuccess Then
        session.CloseConnection
        Set AcquireGate = existingRes
        Exit Function
    End If

    If Not existingRes.Payload Is Nothing Then
        Dim curGate As GateRecord
        Set curGate = existingRes.Payload
        session.CloseConnection

        If curGate.IsCorrupt Then
            res.Init False, "GateCorrupt", "WorkbookGate record is corrupt (" & curGate.CorruptReason & "); manual recovery required.", curGate, "RecoveryRequired"
        ElseIf StrComp(curGate.Stage, "RecoveryRequired", vbTextCompare) = 0 Or _
               StrComp(curGate.Stage, "RemoteSaveStarted", vbTextCompare) = 0 Or _
               StrComp(curGate.Stage, "RemoteCommittedCleanupPending", vbTextCompare) = 0 Then
            res.Init False, "GateRecoveryRequired", "WorkbookGate is in recovery state '" & curGate.Stage & "' held by '" & curGate.Owner & "'.", curGate, "RecoveryRequired"
        Else
            res.Init False, "GateBusy", "WorkbookGate is busy (" & curGate.OperationKind & " by '" & curGate.Owner & "' since " & curGate.CreatedAtIso & "). Retry later.", curGate, "ConflictOrBusy"
        End If
        Set AcquireGate = res
        Exit Function
    End If

    Dim gateToken As String
    If Len(explicitGateToken) > 0 Then
        gateToken = explicitGateToken
    Else
        gateToken = TokenGenerator.GenerateToken()
    End If

    Dim newGate As New GateRecord
    newGate.Owner = owner
    newGate.GateToken = gateToken
    newGate.OperationKind = operationKind
    newGate.Stage = "Active"
    newGate.CreatedAtUtc = UtcClock.GetSystemUtcNow(timeProvider)
    newGate.CreatedAtIso = UtcClock.FormatIsoUtc(newGate.CreatedAtUtc)

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set AcquireGate = txRes
        Exit Function
    End If

    Dim insRes As AppResult
    Set insRes = session.InsertGateRecord(newGate)
    If Not insRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set AcquireGate = insRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        ' Readback to disambiguate UnknownOutcome on AcquireGate
        Dim rbRes As AppResult
        Set rbRes = session.ReadGateRecord()
        session.CloseConnection

        If rbRes.IsSuccess And Not rbRes.Payload Is Nothing Then
            Dim rbGate As GateRecord
            Set rbGate = rbRes.Payload
            If Not rbGate.IsCorrupt And StrComp(rbGate.GateToken, gateToken, vbBinaryCompare) = 0 Then
                res.Init True, "", "", rbGate
                Set AcquireGate = res
                Exit Function
            End If
        End If

        res.Init False, "GateAcquireUnknown", "WorkbookGate acquisition commit outcome is unknown: " & commitRes.ErrorMessage, , "UnknownOutcome"
        Set AcquireGate = res
        Exit Function
    End If

    session.CloseConnection
    res.Init True, "", "", newGate
    Set AcquireGate = res
    Exit Function

CleanupErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    session.CloseConnection
    res.Init False, "GateAcquireError", "Unexpected error acquiring WorkbookGate: " & msg, , "UnknownOutcome"
    Set AcquireGate = res
End Function

Public Function TransitionGateStage( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal expectedGateToken As String, _
    ByVal newStage As String _
) As AppResult
    Dim res As New AppResult
    If StrComp(newStage, "RemoteSaveStarted", vbBinaryCompare) <> 0 And _
       StrComp(newStage, "RemoteCommittedCleanupPending", vbBinaryCompare) <> 0 And _
       StrComp(newStage, "RecoveryRequired", vbBinaryCompare) <> 0 Then
        res.Init False, "InvalidGateStage", "Unsupported WorkbookGate stage '" & newStage & "'.", , "ValidationError"
        Set TransitionGateStage = res
        Exit Function
    End If

    Dim openRes As AppResult
    Set openRes = OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set TransitionGateStage = openRes
        Exit Function
    End If

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set TransitionGateStage = txRes
        Exit Function
    End If

    Dim updRes As AppResult
    Set updRes = session.UpdateGateStage(expectedGateToken, newStage)
    If Not updRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set TransitionGateStage = updRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        Dim rbRes As AppResult
        Set rbRes = session.ReadGateRecord()
        session.CloseConnection
        If rbRes.IsSuccess And Not rbRes.Payload Is Nothing Then
            Dim g As GateRecord
            Set g = rbRes.Payload
            If Not g.IsCorrupt And StrComp(g.GateToken, expectedGateToken, vbBinaryCompare) = 0 And _
               StrComp(g.Stage, newStage, vbBinaryCompare) = 0 Then
                res.Init True, "", "", g
                Set TransitionGateStage = res
                Exit Function
            End If
        End If
        res.Init False, "GateStageUnknown", "WorkbookGate stage update outcome unknown: " & commitRes.ErrorMessage, , "RecoveryRequired"
        Set TransitionGateStage = res
        Exit Function
    End If

    session.CloseConnection
    res.Init True
    Set TransitionGateStage = res
End Function

' Delete Gate iff current record is not RecoveryRequired/RemoteSaveStarted/RemoteCommittedCleanupPending
' and GateToken matches expectedGateToken.
Public Function ConditionalReleaseGate( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal expectedGateToken As String _
) As AppResult
    Dim res As New AppResult
    Dim openRes As AppResult
    Set openRes = OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set ConditionalReleaseGate = openRes
        Exit Function
    End If

    Dim curRes As AppResult
    Set curRes = session.ReadGateRecord()
    If Not curRes.IsSuccess Then
        session.CloseConnection
        Set ConditionalReleaseGate = curRes
        Exit Function
    End If

    If curRes.Payload Is Nothing Then
        session.CloseConnection
        res.Init False, "GateNotFound", "WorkbookGate is already absent; nothing released.", , "ConflictOrBusy"
        Set ConditionalReleaseGate = res
        Exit Function
    End If

    Dim curGate As GateRecord
    Set curGate = curRes.Payload
    If curGate.IsCorrupt Then
        session.CloseConnection
        res.Init False, "GateCorrupt", "Cannot release corrupt WorkbookGate record; manual recovery required.", , "RecoveryRequired"
        Set ConditionalReleaseGate = res
        Exit Function
    End If

    If StrComp(curGate.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        session.CloseConnection
        res.Init False, "GateTokenMismatch", "WorkbookGate token mismatch; refusing to delete another operation's Gate.", , "ConflictOrBusy"
        Set ConditionalReleaseGate = res
        Exit Function
    End If

    If StrComp(curGate.Stage, "Active", vbBinaryCompare) <> 0 Then
        session.CloseConnection
        res.Init False, "GateNotReleasableInStage", "WorkbookGate in stage '" & curGate.Stage & "' cannot be conditionally released without manual verification.", , "RecoveryRequired"
        Set ConditionalReleaseGate = res
        Exit Function
    End If

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set ConditionalReleaseGate = txRes
        Exit Function
    End If

    Dim delRes As AppResult
    Set delRes = session.DeleteGateRecordByToken(expectedGateToken)
    If Not delRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set ConditionalReleaseGate = delRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        Dim rbRes As AppResult
        Set rbRes = session.ReadGateRecord()
        session.CloseConnection
        If rbRes.IsSuccess And rbRes.Payload Is Nothing Then
            res.Init True
            Set ConditionalReleaseGate = res
            Exit Function
        End If
        res.Init False, "GateReleaseUnknown", "WorkbookGate release outcome is unknown: " & commitRes.ErrorMessage, , "RecoveryRequired"
        Set ConditionalReleaseGate = res
        Exit Function
    End If

    session.CloseConnection
    res.Init True
    Set ConditionalReleaseGate = res
End Function

Public Function OpenAndValidate(ByVal session As IDaoSession, ByVal dbPath As String, ByVal readOnlyMode As Boolean) As AppResult
    Dim res As New AppResult
    If session Is Nothing Then
        res.Init False, "NullDaoSession", "DAO session cannot be Nothing.", , "AccessDeniedOrMissing"
        Set OpenAndValidate = res
        Exit Function
    End If

    Dim openRes As AppResult
    Set openRes = session.OpenConnection(dbPath, readOnlyMode)
    If Not openRes.IsSuccess Then
        Set OpenAndValidate = openRes
        Exit Function
    End If

    Dim schemaRes As AppResult
    Set schemaRes = session.ValidateFixedSchema()
    If Not schemaRes.IsSuccess Then
        session.CloseConnection
        Set OpenAndValidate = schemaRes
        Exit Function
    End If

    res.Init True
    Set OpenAndValidate = res
End Function
