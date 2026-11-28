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

' StructureLock and read-only workbook inventory service implementing Q-02 & Q-15:
' - Summary conclusion priority: RecoveryRequired > Unknown > Not safe > Safe at scan time.
' - ColumnLock expiration uses unified EffectiveExpiryAt = LeaseExpiresAtUtc + 5 min.
' - Expired ColumnLocks are reported but do NOT block LOCK alone.
' - Valid or expired StructureLock blocks new checkouts and LOCK until explicit UNLOCK by owner.

Public Function ScanInventory( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    Optional ByVal timeProvider As ITimeProvider = Nothing _
) As AppResult
    Dim res As New AppResult
    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, True)
    If Not openRes.IsSuccess Then
        Set ScanInventory = openRes
        Exit Function
    End If

    Dim inv As New LockInventory
    Dim hasRecoveryRequired As Boolean
    Dim hasUnknown As Boolean
    Dim hasNotSafe As Boolean

    ' 1. Gate inspection
    Dim gRes As AppResult
    Set gRes = session.ReadGateRecord()
    If Not gRes.IsSuccess Then
        hasUnknown = True
        inv.GateReadError = gRes.ErrorMessage
        inv.DiagnosticReasons.Add "WorkbookGate unreadable: " & gRes.ErrorMessage
    ElseIf Not gRes.Payload Is Nothing Then
        Set inv.GateRecord = gRes.Payload
        If inv.GateRecord.IsCorrupt Then
            hasUnknown = True
            inv.DiagnosticReasons.Add "WorkbookGate corrupt: " & inv.GateRecord.CorruptReason
        Else
            hasRecoveryRequired = True
            inv.DiagnosticReasons.Add "WorkbookGate present (" & inv.GateRecord.Stage & ", owner=" & inv.GateRecord.Owner & ", op=" & inv.GateRecord.OperationKind & ")"
        End If
    End If

    ' 2. StructureLock inspection
    Dim sRes As AppResult
    Set sRes = session.ReadStructureLockRecord()
    If Not sRes.IsSuccess Then
        hasUnknown = True
        inv.StructureReadError = sRes.ErrorMessage
        inv.DiagnosticReasons.Add "StructureLocks unreadable: " & sRes.ErrorMessage
    ElseIf Not sRes.Payload Is Nothing Then
        Set inv.StructureLock = sRes.Payload
        If inv.StructureLock.IsCorrupt Then
            hasUnknown = True
            inv.DiagnosticReasons.Add "StructureLock corrupt: " & inv.StructureLock.CorruptReason
        Else
            hasNotSafe = True
            inv.DiagnosticReasons.Add "StructureLock held by '" & inv.StructureLock.Username & "' (expires " & inv.StructureLock.LeaseExpiresAtIso & ")"
        End If
    End If

    ' 3. ColumnLocks inspection using unified EffectiveExpiryAt
    Dim cRes As AppResult
    Set cRes = session.ReadAllColumnLocks()
    If Not cRes.IsSuccess Then
        hasUnknown = True
        inv.ColumnLocksReadError = cRes.ErrorMessage
        inv.DiagnosticReasons.Add "ColumnLocks unreadable: " & cRes.ErrorMessage
    Else
        Dim nowUtc As Date
        nowUtc = UtcClock.GetSystemUtcNow(timeProvider)

        Dim colRec As ColumnLockRecord
        For Each colRec In cRes.Payload
            inv.ColumnLocks.Add colRec
            If colRec.IsCorrupt Then
                hasUnknown = True
                inv.DiagnosticReasons.Add "Corrupt ColumnLock " & colRec.SheetName & ":" & colRec.StudyName & " (" & colRec.CorruptReason & ")"
            Else
                Dim actRes As AppResult
                Set actRes = UtcClock.IsColumnLeaseActive(nowUtc, colRec.LeaseExpiresAtUtc)
                If Not actRes.IsSuccess Then
                    hasUnknown = True
                    inv.DiagnosticReasons.Add "ColumnLock expiry overflow on " & colRec.SheetName & ":" & colRec.StudyName
                ElseIf CBool(actRes.Payload) Then
                    hasNotSafe = True
                    inv.DiagnosticReasons.Add "Active ColumnLock " & colRec.SheetName & ":" & colRec.StudyName & " held by '" & colRec.Username & "'"
                Else
                    inv.DiagnosticReasons.Add "Expired ColumnLock (non-blocking) " & colRec.SheetName & ":" & colRec.StudyName & " by '" & colRec.Username & "'"
                End If
            End If
        Next colRec
    End If

    session.CloseConnection

    ' Priority: RecoveryRequired > Unknown > Not safe > Safe at scan time
    If hasRecoveryRequired Then
        inv.SummaryConclusion = "RecoveryRequired"
    ElseIf hasUnknown Then
        inv.SummaryConclusion = "Unknown"
    ElseIf hasNotSafe Then
        inv.SummaryConclusion = "Not safe"
    Else
        inv.SummaryConclusion = "Safe at scan time"
    End If

    res.Init True, "", "", inv
    Set ScanInventory = res
End Function

' Q-15 LOCK short transaction:
' Inside held Gate, start DAO transaction, re-read StructureLock & all ColumnLocks,
' insert StructureLock if safe, re-scan ColumnLocks inside transaction, delete Gate by GateToken, and Commit.
Public Function AcquireStructureLock( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal username As String, _
    ByVal durationMinutes As Long, _
    ByVal expectedGateToken As String, _
    Optional ByVal timeProvider As ITimeProvider = Nothing _
) As AppResult
    Dim res As New AppResult
    If durationMinutes <= 0 Then
        res.Init False, "InvalidDuration", "Maintenance duration must be a positive integer.", , "ValidationError"
        Set AcquireStructureLock = res
        Exit Function
    End If

    Dim nowUtc As Date
    nowUtc = UtcClock.GetSystemUtcNow(timeProvider)

    Dim expRes As AppResult
    Set expRes = UtcClock.AddMinutesSafe(nowUtc, CDbl(durationMinutes))
    If Not expRes.IsSuccess Then
        Set AcquireStructureLock = expRes
        Exit Function
    End If
    Dim expiresUtc As Date
    expiresUtc = CDate(expRes.Payload)

    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set AcquireStructureLock = openRes
        Exit Function
    End If

    ' Verify our Gate is still active
    Dim gRes As AppResult
    Set gRes = session.ReadGateRecord()
    If Not gRes.IsSuccess Or gRes.Payload Is Nothing Then
        session.CloseConnection
        res.Init False, "GateNotHeld", "WorkbookGate missing before StructureLock transaction.", , "ConflictOrBusy"
        Set AcquireStructureLock = res
        Exit Function
    End If
    Dim curGate As GateRecord
    Set curGate = gRes.Payload
    If curGate.IsCorrupt Or StrComp(curGate.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        session.CloseConnection
        res.Init False, "GateTokenMismatch", "WorkbookGate token mismatch before StructureLock transaction.", , "ConflictOrBusy"
        Set AcquireStructureLock = res
        Exit Function
    End If

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set AcquireStructureLock = txRes
        Exit Function
    End If

    ' Re-read StructureLock and all ColumnLocks inside transaction
    Dim blkReason As String
    Dim blkCode As String
    Dim blkCategory As String
    If Not CheckSafeForStructureLock(session, nowUtc, blkCode, blkReason, blkCategory) Then
        session.RollbackTransaction
        session.CloseConnection
        res.Init False, blkCode, blkReason, , blkCategory
        Set AcquireStructureLock = res
        Exit Function
    End If

    Dim newLock As New StructureLockRecord
    newLock.Username = username
    newLock.LeaseStartedAtUtc = nowUtc
    newLock.LeaseStartedAtIso = UtcClock.FormatIsoUtc(nowUtc)
    newLock.LeaseExpiresAtUtc = expiresUtc
    newLock.LeaseExpiresAtIso = UtcClock.FormatIsoUtc(expiresUtc)

    Dim insRes As AppResult
    Set insRes = session.InsertStructureLockRecord(newLock)
    If Not insRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set AcquireStructureLock = insRes
        Exit Function
    End If

    ' Re-scan all ColumnLocks inside transaction after insert
    If Not CheckColumnLocksSafe(session, nowUtc, blkCode, blkReason, blkCategory) Then
        session.RollbackTransaction
        session.CloseConnection
        res.Init False, blkCode, blkReason, , blkCategory
        Set AcquireStructureLock = res
        Exit Function
    End If

    ' Delete Gate inside the same DAO transaction (Q-15)
    Dim delGateRes As AppResult
    Set delGateRes = session.DeleteGateRecordByToken(expectedGateToken)
    If Not delGateRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set AcquireStructureLock = delGateRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        Set AcquireStructureLock = DisambiguateLockCommitUnknown(session, username, newLock.LeaseStartedAtUtc, expectedGateToken, commitRes.ErrorMessage)
        session.CloseConnection
        Exit Function
    End If

    session.CloseConnection
    res.Init True, "", "", newLock
    Set AcquireStructureLock = res
End Function

' Q-15 UNLOCK short transaction:
' Inside held Gate, re-read StructureLock; verify case-insensitive Owner match;
' delete StructureLock and Gate in same transaction.
Public Function UnlockStructureLock( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal currentUsername As String, _
    ByVal expectedGateToken As String _
) As AppResult
    Dim res As New AppResult
    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set UnlockStructureLock = openRes
        Exit Function
    End If

    Dim gRes As AppResult
    Set gRes = session.ReadGateRecord()
    If Not gRes.IsSuccess Or gRes.Payload Is Nothing Then
        session.CloseConnection
        res.Init False, "GateNotHeld", "WorkbookGate missing before UNLOCK transaction.", , "ConflictOrBusy"
        Set UnlockStructureLock = res
        Exit Function
    End If
    Dim curGate As GateRecord
    Set curGate = gRes.Payload
    If curGate.IsCorrupt Or StrComp(curGate.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        session.CloseConnection
        res.Init False, "GateTokenMismatch", "WorkbookGate token mismatch before UNLOCK transaction.", , "ConflictOrBusy"
        Set UnlockStructureLock = res
        Exit Function
    End If

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set UnlockStructureLock = txRes
        Exit Function
    End If

    Dim sRes As AppResult
    Set sRes = session.ReadStructureLockRecord()
    If Not sRes.IsSuccess Then
        ' Unknown read inside Gate: rollback and retain Gate -> RecoveryRequired
        session.RollbackTransaction
        session.CloseConnection
        res.Init False, "StructureLockUnknown", "StructureLock unreadable during UNLOCK: " & sRes.ErrorMessage, , "RecoveryRequired"
        Set UnlockStructureLock = res
        Exit Function
    End If

    If sRes.Payload Is Nothing Then
        ' Already cleared by another operation: delete Gate in same transaction and inform caller
        Dim delG1 As AppResult
        Set delG1 = session.DeleteGateRecordByToken(expectedGateToken)
        If Not delG1.IsSuccess Then
            session.RollbackTransaction
            session.CloseConnection
            Set UnlockStructureLock = delG1
            Exit Function
        End If
        Dim c1 As AppResult
        Set c1 = session.CommitTransaction()
        session.CloseConnection
        If c1.IsSuccess Then
            res.Init False, "StructureLockAlreadyCleared", "StructureLock was already cleared by another operation.", , "ConflictOrBusy"
        Else
            res.Init False, "UnlockCommitUnknown", "StructureLock already absent, but Gate release commit is unknown.", , "RecoveryRequired"
        End If
        Set UnlockStructureLock = res
        Exit Function
    End If

    Dim curStruct As StructureLockRecord
    Set curStruct = sRes.Payload
    If curStruct.IsCorrupt Then
        session.RollbackTransaction
        session.CloseConnection
        res.Init False, "StructureLockCorrupt", "StructureLock record is corrupt; manual recovery required.", , "RecoveryRequired"
        Set UnlockStructureLock = res
        Exit Function
    End If

    If Not UserIdentity.IsSameUser(currentUsername, curStruct.Username) Then
        ' Owner mismatch: do NOT delete StructureLock; release Gate in same transaction and reject
        Dim delG2 As AppResult
        Set delG2 = session.DeleteGateRecordByToken(expectedGateToken)
        If Not delG2.IsSuccess Then
            session.RollbackTransaction
            session.CloseConnection
            Set UnlockStructureLock = delG2
            Exit Function
        End If
        Dim c2 As AppResult
        Set c2 = session.CommitTransaction()
        session.CloseConnection
        res.Init False, "StructureUnlockUnauthorized", "Only owner '" & curStruct.Username & "' can unlock StructureLock (current user: '" & currentUsername & "').", , "ConflictOrBusy"
        Set UnlockStructureLock = res
        Exit Function
    End If

    Dim delStructRes As AppResult
    Set delStructRes = session.DeleteStructureLockRecord(curStruct.Username)
    If Not delStructRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set UnlockStructureLock = delStructRes
        Exit Function
    End If

    Dim delGateRes As AppResult
    Set delGateRes = session.DeleteGateRecordByToken(expectedGateToken)
    If Not delGateRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set UnlockStructureLock = delGateRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        Set UnlockStructureLock = DisambiguateUnlockCommitUnknown(session, curStruct.Username, expectedGateToken, commitRes.ErrorMessage)
        session.CloseConnection
        Exit Function
    End If

    session.CloseConnection
    res.Init True
    Set UnlockStructureLock = res
End Function

Private Function CheckSafeForStructureLock( _
    ByVal session As IDaoSession, _
    ByVal nowUtc As Date, _
    ByRef outCode As String, _
    ByRef outReason As String, _
    ByRef outCategory As String _
) As Boolean
    Dim sRes As AppResult
    Set sRes = session.ReadStructureLockRecord()
    If Not sRes.IsSuccess Then
        outCode = sRes.ErrorCode
        outReason = sRes.ErrorMessage
        outCategory = "UnknownOutcome"
        Exit Function
    End If
    If Not sRes.Payload Is Nothing Then
        Dim s As StructureLockRecord
        Set s = sRes.Payload
        If s.IsCorrupt Then
            outCode = "StructureLockCorrupt"
            outReason = s.CorruptReason
            outCategory = "UnknownOutcome"
        Else
            outCode = "StructureLockExists"
            outReason = "Existing StructureLock held by '" & s.Username & "' blocks LOCK."
            outCategory = "ConflictOrBusy"
        End If
        Exit Function
    End If

    CheckSafeForStructureLock = CheckColumnLocksSafe(session, nowUtc, outCode, outReason, outCategory)
End Function

Private Function CheckColumnLocksSafe( _
    ByVal session As IDaoSession, _
    ByVal nowUtc As Date, _
    ByRef outCode As String, _
    ByRef outReason As String, _
    ByRef outCategory As String _
) As Boolean
    Dim cRes As AppResult
    Set cRes = session.ReadAllColumnLocks()
    If Not cRes.IsSuccess Then
        outCode = cRes.ErrorCode
        outReason = cRes.ErrorMessage
        outCategory = "UnknownOutcome"
        Exit Function
    End If

    Dim colRec As ColumnLockRecord
    For Each colRec In cRes.Payload
        If colRec.IsCorrupt Then
            outCode = "CorruptColumnLock"
            outReason = "Corrupt ColumnLock on " & colRec.SheetName & ":" & colRec.StudyName
            outCategory = "UnknownOutcome"
            Exit Function
        End If
        Dim actRes As AppResult
        Set actRes = UtcClock.IsColumnLeaseActive(nowUtc, colRec.LeaseExpiresAtUtc)
        If Not actRes.IsSuccess Then
            outCode = actRes.ErrorCode
            outReason = actRes.ErrorMessage
            outCategory = "UnknownOutcome"
            Exit Function
        End If
        If CBool(actRes.Payload) Then
            outCode = "ActiveColumnLockBlocks"
            outReason = "Active ColumnLock on " & colRec.SheetName & ":" & colRec.StudyName & " held by '" & colRec.Username & "'."
            outCategory = "ConflictOrBusy"
            Exit Function
        End If
    Next colRec

    CheckColumnLocksSafe = True
End Function

Private Function DisambiguateLockCommitUnknown( _
    ByVal session As IDaoSession, _
    ByVal username As String, _
    ByVal startedAtUtc As Date, _
    ByVal expectedGateToken As String, _
    ByVal commitMsg As String _
) As AppResult
    Dim res As New AppResult
    Dim gRes As AppResult, sRes As AppResult
    Set gRes = session.ReadGateRecord()
    Set sRes = session.ReadStructureLockRecord()

    If Not gRes.IsSuccess Or Not sRes.IsSuccess Then
        res.Init False, "StructureLockCommitUnknown", "LOCK CommitTrans uncertain and readback failed (" & commitMsg & ").", , "RecoveryRequired"
        Set DisambiguateLockCommitUnknown = res
        Exit Function
    End If

    If gRes.Payload Is Nothing And Not sRes.Payload Is Nothing Then
        Dim s As StructureLockRecord
        Set s = sRes.Payload
        If Not s.IsCorrupt And UserIdentity.IsSameUser(s.Username, username) And DateDiff("s", startedAtUtc, s.LeaseStartedAtUtc) = 0 Then
            res.Init True, "LockedAfterUnknownResponse", "StructureLock confirmed committed via readback.", s
            Set DisambiguateLockCommitUnknown = res
            Exit Function
        End If
    End If

    If sRes.Payload Is Nothing And Not gRes.Payload Is Nothing Then
        Dim g As GateRecord
        Set g = gRes.Payload
        If Not g.IsCorrupt And StrComp(g.GateToken, expectedGateToken, vbBinaryCompare) = 0 Then
            res.Init False, "StructureLockRolledBackAfterUnknown", "LOCK CommitTrans failed (" & commitMsg & "); readback confirms no StructureLock created.", , "ConflictOrBusy"
            Set DisambiguateLockCommitUnknown = res
            Exit Function
        End If
    End If

    res.Init False, "StructureLockRecoveryRequired", "Inconsistent state after LOCK CommitTrans (" & commitMsg & "); manual recovery required.", , "RecoveryRequired"
    Set DisambiguateLockCommitUnknown = res
End Function

Private Function DisambiguateUnlockCommitUnknown( _
    ByVal session As IDaoSession, _
    ByVal expectedOwner As String, _
    ByVal expectedGateToken As String, _
    ByVal commitMsg As String _
) As AppResult
    Dim res As New AppResult
    Dim gRes As AppResult, sRes As AppResult
    Set gRes = session.ReadGateRecord()
    Set sRes = session.ReadStructureLockRecord()

    If Not gRes.IsSuccess Or Not sRes.IsSuccess Then
        res.Init False, "StructureUnlockCommitUnknown", "UNLOCK CommitTrans uncertain and readback failed (" & commitMsg & ").", , "RecoveryRequired"
        Set DisambiguateUnlockCommitUnknown = res
        Exit Function
    End If

    If gRes.Payload Is Nothing And sRes.Payload Is Nothing Then
        res.Init True, "UnlockedAfterUnknownResponse", "StructureLock removal confirmed via readback."
        Set DisambiguateUnlockCommitUnknown = res
        Exit Function
    End If

    If Not sRes.Payload Is Nothing And Not gRes.Payload Is Nothing Then
        Dim s As StructureLockRecord, g As GateRecord
        Set s = sRes.Payload
        Set g = gRes.Payload
        If Not s.IsCorrupt And UserIdentity.IsSameUser(s.Username, expectedOwner) And _
           Not g.IsCorrupt And StrComp(g.GateToken, expectedGateToken, vbBinaryCompare) = 0 Then
            res.Init False, "StructureUnlockRolledBackAfterUnknown", "UNLOCK CommitTrans failed (" & commitMsg & "); StructureLock remains intact.", , "ConflictOrBusy"
            Set DisambiguateUnlockCommitUnknown = res
            Exit Function
        End If
    End If

    res.Init False, "StructureUnlockRecoveryRequired", "Inconsistent state after UNLOCK CommitTrans (" & commitMsg & "); manual recovery required.", , "RecoveryRequired"
    Set DisambiguateUnlockCommitUnknown = res
End Function
