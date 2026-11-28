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

' ColumnLocks / LeaseBatch atomic coordination service implementing:
' - Q-13 / R-01: Unified EffectiveExpiryAt = LeaseExpiresAtUtc + 5 minutes.
' - R-05: Business batch write/update/delete + Gate deletion share one DAO transaction.
' - Q-11 / Q-16: CommitTrans Unknown readback disambiguation.

Public Function CheckoutOrTakeoverBatch( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal username As String, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal leaseMinutes As Long, _
    ByVal expectedGateToken As String, _
    Optional ByVal timeProvider As ITimeProvider = Nothing, _
    Optional ByVal explicitBatchToken As String = vbNullString _
) As AppResult
    Dim res As New AppResult
    If orderedStudies Is Nothing Or orderedStudies.Count = 0 Then
        res.Init False, "EmptyStudySelection", "At least one Study column is required.", , "ValidationError"
        Set CheckoutOrTakeoverBatch = res
        Exit Function
    End If

    If leaseMinutes < 5 Or leaseMinutes > 120 Then
        res.Init False, "InvalidLeaseMinutes", "Lease duration must be an integer between 5 and 120 minutes.", , "ValidationError"
        Set CheckoutOrTakeoverBatch = res
        Exit Function
    End If

    Dim batchColsText As String
    batchColsText = JoinStudiesHash(orderedStudies)
    If InStr(1, batchColsText, "#", vbBinaryCompare) > 0 Then
        ' Note: '#' is delimiter; validate individual study names contain no '#'
        Dim chkStudy As Variant
        For Each chkStudy In orderedStudies
            If InStr(1, CStr(chkStudy), "#", vbBinaryCompare) > 0 Then
                res.Init False, "IllegalStudyCharacter", "Study name cannot contain '#': '" & CStr(chkStudy) & "'.", , "ValidationError"
                Set CheckoutOrTakeoverBatch = res
                Exit Function
            End If
        Next chkStudy
    End If

    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set CheckoutOrTakeoverBatch = openRes
        Exit Function
    End If

    ' 1. Verify Gate is still held by expectedGateToken
    Dim gateCheck As AppResult
    Set gateCheck = VerifyActiveGateHeld(session, expectedGateToken)
    If Not gateCheck.IsSuccess Then
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = gateCheck
        Exit Function
    End If

    ' 2. Re-read StructureLock inside Gate
    Dim structRes As AppResult
    Set structRes = session.ReadStructureLockRecord()
    If Not structRes.IsSuccess Then
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = structRes
        Exit Function
    End If
    If Not structRes.Payload Is Nothing Then
        session.CloseConnection
        res.Init False, "BlockedByStructureLock", "Checkout blocked because StructureLock is present.", , "ConflictOrBusy"
        Set CheckoutOrTakeoverBatch = res
        Exit Function
    End If

    ' 3. Re-read all ColumnLocks on this sheet to validate availability / full-batch takeover
    Dim allLocksRes As AppResult
    Set allLocksRes = session.ReadAllColumnLocks()
    If Not allLocksRes.IsSuccess Then
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = allLocksRes
        Exit Function
    End If

    Dim nowUtc As Date
    nowUtc = UtcClock.GetSystemUtcNow(timeProvider)

    Dim eligRes As AppResult
    Set eligRes = ValidateCheckoutEligibility(allLocksRes.Payload, sheetName, orderedStudies, username, nowUtc)
    If Not eligRes.IsSuccess Then
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = eligRes
        Exit Function
    End If

    ' Validate that eligRes.Payload is an object before Set
    If IsObject(eligRes.Payload) Then
        If Not eligRes.Payload Is Nothing Then
            Dim expandedStudies As Collection
            Set expandedStudies = eligRes.Payload
            If expandedStudies.Count > 0 Then
                Set orderedStudies = expandedStudies
                batchColsText = JoinStudiesHash(orderedStudies)
            End If
        End If
    End If

    ' 4. Build target records and commit all-or-nothing with Gate deletion (R-05)
    Dim expRes As AppResult
    Set expRes = UtcClock.AddMinutesSafe(nowUtc, leaseMinutes)
    If Not expRes.IsSuccess Then
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = expRes
        Exit Function
    End If
    Dim expiresUtc As Date
    expiresUtc = CDate(expRes.Payload)

    Dim batchToken As String
    If Len(explicitBatchToken) > 0 Then
        batchToken = explicitBatchToken
    Else
        batchToken = TokenGenerator.GenerateToken()
    End If

    Dim recordsToWrite As New Collection
    Dim sIdx As Long
    For sIdx = 1 To orderedStudies.Count
        Dim rec As ColumnLockRecord
        Set rec = New ColumnLockRecord
        rec.SheetName = sheetName
        rec.StudyName = CStr(orderedStudies(sIdx))
        rec.Username = username
        rec.Token = batchToken
        rec.LeaseStartedAtUtc = nowUtc
        rec.LeaseStartedAtIso = UtcClock.FormatIsoUtc(nowUtc)
        rec.LeaseExpiresAtUtc = expiresUtc
        rec.LeaseExpiresAtIso = UtcClock.FormatIsoUtc(expiresUtc)
        rec.BatchColumns = batchColsText
        recordsToWrite.Add rec
    Next sIdx

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = txRes
        Exit Function
    End If

    Dim idxW As Long
    For idxW = 1 To recordsToWrite.Count
        Dim wRec As ColumnLockRecord
        Set wRec = recordsToWrite(idxW)
        Dim upRes As AppResult
        Set upRes = session.UpsertColumnLockRecord(wRec)
        If Not upRes.IsSuccess Then
            session.RollbackTransaction
            session.CloseConnection
            Set CheckoutOrTakeoverBatch = upRes
            Exit Function
        End If
    Next idxW

    Dim delGateRes As AppResult
    Set delGateRes = session.DeleteGateRecordByToken(expectedGateToken)
    If Not delGateRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set CheckoutOrTakeoverBatch = delGateRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        ' Q-11 CommitTrans Unknown readback disambiguation
        Set CheckoutOrTakeoverBatch = DisambiguateCheckoutCommitUnknown(session, sheetName, orderedStudies, recordsToWrite, batchToken, expectedGateToken, commitRes.ErrorMessage)
        session.CloseConnection
        Exit Function
    End If

    session.CloseConnection
    res.Init True, "", "", recordsToWrite
    Set CheckoutOrTakeoverBatch = res
End Function

Public Function RenewBatch( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal username As String, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedBatchToken As String, _
    ByVal leaseMinutes As Long, _
    ByVal expectedGateToken As String, _
    Optional ByVal timeProvider As ITimeProvider = Nothing _
) As AppResult
    Dim res As New AppResult
    If leaseMinutes < 5 Or leaseMinutes > 120 Then
        res.Init False, "InvalidLeaseMinutes", "Renew duration must be an integer between 5 and 120 minutes.", , "ValidationError"
        Set RenewBatch = res
        Exit Function
    End If

    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set RenewBatch = openRes
        Exit Function
    End If

    Dim gateCheck As AppResult
    Set gateCheck = VerifyActiveGateHeld(session, expectedGateToken)
    If Not gateCheck.IsSuccess Then
        session.CloseConnection
        Set RenewBatch = gateCheck
        Exit Function
    End If

    Dim nowUtc As Date
    nowUtc = UtcClock.GetSystemUtcNow(timeProvider)

    Dim verifyRes As AppResult
    Set verifyRes = VerifyOwnedBatchInStore(session, username, sheetName, orderedStudies, expectedBatchToken, nowUtc, True)
    If Not verifyRes.IsSuccess Then
        session.CloseConnection
        Set RenewBatch = verifyRes
        Exit Function
    End If

    Dim existingRecords As Collection
    Set existingRecords = verifyRes.Payload
    Dim oldExpiresUtc As Date
    oldExpiresUtc = existingRecords(1).LeaseExpiresAtUtc

    Dim expRes As AppResult
    Set expRes = UtcClock.AddMinutesSafe(nowUtc, leaseMinutes)
    If Not expRes.IsSuccess Then
        session.CloseConnection
        Set RenewBatch = expRes
        Exit Function
    End If
    Dim newExpiresUtc As Date
    newExpiresUtc = CDate(expRes.Payload)

    Dim updatedRecords As New Collection
    Dim origIdx As Long
    For origIdx = 1 To existingRecords.Count
        Dim origRec As ColumnLockRecord
        Set origRec = existingRecords(origIdx)
        Dim upd As ColumnLockRecord
        Set upd = origRec.Clone()
        upd.LeaseExpiresAtUtc = newExpiresUtc
        upd.LeaseExpiresAtIso = UtcClock.FormatIsoUtc(newExpiresUtc)
        updatedRecords.Add upd
    Next origIdx

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set RenewBatch = txRes
        Exit Function
    End If

    Dim wIdx As Long
    For wIdx = 1 To updatedRecords.Count
        Dim wRec As ColumnLockRecord
        Set wRec = updatedRecords(wIdx)
        Dim upRes As AppResult
        Set upRes = session.UpsertColumnLockRecord(wRec)
        If Not upRes.IsSuccess Then
            session.RollbackTransaction
            session.CloseConnection
            Set RenewBatch = upRes
            Exit Function
        End If
    Next wIdx

    Dim delGateRes As AppResult
    Set delGateRes = session.DeleteGateRecordByToken(expectedGateToken)
    If Not delGateRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set RenewBatch = delGateRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        ' Q-16 Renew CommitTrans Unknown readback
        Set RenewBatch = DisambiguateRenewCommitUnknown(session, sheetName, orderedStudies, expectedBatchToken, oldExpiresUtc, newExpiresUtc, expectedGateToken, commitRes.ErrorMessage)
        session.CloseConnection
        Exit Function
    End If

    session.CloseConnection
    res.Init True, "", "", updatedRecords
    Set RenewBatch = res
End Function

' Verify full LeaseBatch ownership, structure absence, and EffectiveExpiryAt inside Gate (used by Submit precheck & Abandon).
Public Function VerifyBatchOwnedAndActive( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal username As String, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedBatchToken As String, _
    Optional ByVal timeProvider As ITimeProvider = Nothing _
) As AppResult
    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, True)
    If Not openRes.IsSuccess Then
        Set VerifyBatchOwnedAndActive = openRes
        Exit Function
    End If

    Dim structRes As AppResult
    Set structRes = session.ReadStructureLockRecord()
    If Not structRes.IsSuccess Then
        session.CloseConnection
        Set VerifyBatchOwnedAndActive = structRes
        Exit Function
    End If
    If Not structRes.Payload Is Nothing Then
        session.CloseConnection
        Dim blk As New AppResult
        blk.Init False, "BlockedByStructureLock", "Operation blocked because StructureLock is present.", , "ConflictOrBusy"
        Set VerifyBatchOwnedAndActive = blk
        Exit Function
    End If

    Dim nowUtc As Date
    nowUtc = UtcClock.GetSystemUtcNow(timeProvider)
    Set VerifyBatchOwnedAndActive = VerifyOwnedBatchInStore(session, username, sheetName, orderedStudies, expectedBatchToken, nowUtc, True)
    session.CloseConnection
End Function

' Atomically delete full LeaseBatch and current WorkbookGate in one DAO transaction (Abandon & Submit cleanup).
Public Function ReleaseBatchAndGate( _
    ByVal session As IDaoSession, _
    ByVal dbPath As String, _
    ByVal username As String, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedBatchToken As String, _
    ByVal expectedGateToken As String, _
    Optional ByVal enforceEffectiveExpiry As Boolean = True, _
    Optional ByVal timeProvider As ITimeProvider = Nothing _
) As AppResult
    Dim res As New AppResult
    Dim gateSvc As New WorkbookGateService
    Dim openRes As AppResult
    Set openRes = gateSvc.OpenAndValidate(session, dbPath, False)
    If Not openRes.IsSuccess Then
        Set ReleaseBatchAndGate = openRes
        Exit Function
    End If

    ' Gate must be present and held by expectedGateToken (Active or RemoteCommittedCleanupPending)
    Dim gRes As AppResult
    Set gRes = session.ReadGateRecord()
    If Not gRes.IsSuccess Then
        session.CloseConnection
        Set ReleaseBatchAndGate = gRes
        Exit Function
    End If
    If gRes.Payload Is Nothing Then
        session.CloseConnection
        res.Init False, "GateMissing", "WorkbookGate missing before batch release.", , "ConflictOrBusy"
        Set ReleaseBatchAndGate = res
        Exit Function
    End If
    Dim gRec As GateRecord
    Set gRec = gRes.Payload
    If gRec.IsCorrupt Or StrComp(gRec.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        session.CloseConnection
        res.Init False, "GateTokenMismatch", "WorkbookGate token mismatch or corrupt before release.", , "ConflictOrBusy"
        Set ReleaseBatchAndGate = res
        Exit Function
    End If

    Dim nowUtc As Date
    nowUtc = UtcClock.GetSystemUtcNow(timeProvider)

    Dim verifyRes As AppResult
    Set verifyRes = VerifyOwnedBatchInStore(session, username, sheetName, orderedStudies, expectedBatchToken, nowUtc, enforceEffectiveExpiry)
    If Not verifyRes.IsSuccess Then
        session.CloseConnection
        Set ReleaseBatchAndGate = verifyRes
        Exit Function
    End If

    Dim txRes As AppResult
    Set txRes = session.BeginTransaction()
    If Not txRes.IsSuccess Then
        session.CloseConnection
        Set ReleaseBatchAndGate = txRes
        Exit Function
    End If

    Dim sItem As Variant
    For Each sItem In orderedStudies
        Dim delColRes As AppResult
        Set delColRes = session.DeleteColumnLockRecord(sheetName, CStr(sItem), expectedBatchToken)
        If Not delColRes.IsSuccess Then
            session.RollbackTransaction
            session.CloseConnection
            Set ReleaseBatchAndGate = delColRes
            Exit Function
        End If
    Next sItem

    Dim delGateRes As AppResult
    Set delGateRes = session.DeleteGateRecordByToken(expectedGateToken)
    If Not delGateRes.IsSuccess Then
        session.RollbackTransaction
        session.CloseConnection
        Set ReleaseBatchAndGate = delGateRes
        Exit Function
    End If

    Dim commitRes As AppResult
    Set commitRes = session.CommitTransaction()
    If Not commitRes.IsSuccess Then
        Set ReleaseBatchAndGate = DisambiguateReleaseCommitUnknown(session, sheetName, orderedStudies, expectedBatchToken, expectedGateToken, commitRes.ErrorMessage)
        session.CloseConnection
        Exit Function
    End If

    session.CloseConnection
    res.Init True
    Set ReleaseBatchAndGate = res
End Function

Private Function VerifyActiveGateHeld(ByVal session As IDaoSession, ByVal expectedGateToken As String) As AppResult
    Dim res As New AppResult
    Dim gRes As AppResult
    Set gRes = session.ReadGateRecord()
    If Not gRes.IsSuccess Then
        Set VerifyActiveGateHeld = gRes
        Exit Function
    End If
    If gRes.Payload Is Nothing Then
        res.Init False, "GateNotHeld", "WorkbookGate is not held.", , "ConflictOrBusy"
        Set VerifyActiveGateHeld = res
        Exit Function
    End If
    Dim g As GateRecord
    Set g = gRes.Payload
    If g.IsCorrupt Or StrComp(g.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        res.Init False, "GateTokenMismatch", "WorkbookGate is held by a different operation or corrupt.", , "ConflictOrBusy"
        Set VerifyActiveGateHeld = res
        Exit Function
    End If
    res.Init True
    Set VerifyActiveGateHeld = res
End Function

Private Function ValidateCheckoutEligibility( _
    ByVal allLocks As Collection, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal username As String, _
    ByVal nowUtc As Date _
) As AppResult
    Dim res As New AppResult
    Dim sheetLocks As New Collection
    Dim rec As ColumnLockRecord

    For Each rec In allLocks
        If StrComp(rec.SheetName, sheetName, vbTextCompare) = 0 Then
            sheetLocks.Add rec
        End If
    Next rec

    ' Track active batches touched so partial selection of an active own batch is rejected unless whole BatchColumns selected
    Dim sItem As Variant
    For Each sItem In orderedStudies
        Dim study As String
        study = CStr(sItem)
        Dim found As ColumnLockRecord
        Set found = FindLockByStudy(sheetLocks, study)

        If Not found Is Nothing Then
            If found.IsCorrupt Then
                res.Init False, "CorruptColumnLock", "ColumnLock for '" & sheetName & ":" & study & "' is corrupt (" & found.CorruptReason & ").", , "UnknownOutcome"
                Set ValidateCheckoutEligibility = res
                Exit Function
            End If

            Dim actRes As AppResult
            Set actRes = UtcClock.IsColumnLeaseActive(nowUtc, found.LeaseExpiresAtUtc)
            If Not actRes.IsSuccess Then
                Set ValidateCheckoutEligibility = actRes
                Exit Function
            End If

            If CBool(actRes.Payload) Then
                ' Active lease (now < EffectiveExpiryAt)
                If Not UserIdentity.IsSameUser(found.Username, username) Then
                    res.Init False, "ColumnLockedByOther", "Column '" & study & "' is locked by '" & found.Username & "' until EffectiveExpiryAt.", , "ConflictOrBusy"
                    Set ValidateCheckoutEligibility = res
                    Exit Function
                End If

                ' Same user active batch takeover: ALL members of found.BatchColumns must be included in orderedStudies and share Token
                Dim batchMembers() As String
                batchMembers = Split(found.BatchColumns, "#")
                Dim m As Long
                For m = LBound(batchMembers) To UBound(batchMembers)
                    Dim memStudy As String
                    memStudy = batchMembers(m)
                    If Not CollectionContainsStudy(orderedStudies, memStudy) Then
                        res.Init False, "IncompleteBatchTakeover", "Active LeaseBatch member '" & memStudy & "' must be included for full-batch takeover.", , "ValidationError"
                        Set ValidateCheckoutEligibility = res
                        Exit Function
                    End If
                    Dim memRec As ColumnLockRecord
                    Set memRec = FindLockByStudy(sheetLocks, memStudy)
                    If memRec Is Nothing Then
                        res.Init False, "InconsistentBatch", "Active LeaseBatch member '" & memStudy & "' is missing from database.", , "UnknownOutcome"
                        Set ValidateCheckoutEligibility = res
                        Exit Function
                    End If
                    If memRec.IsCorrupt Or StrComp(memRec.Token, found.Token, vbBinaryCompare) <> 0 Or _
                       Not UserIdentity.IsSameUser(memRec.Username, found.Username) Then
                        res.Init False, "InconsistentBatch", "Active LeaseBatch metadata mismatch for '" & memStudy & "'.", , "UnknownOutcome"
                        Set ValidateCheckoutEligibility = res
                        Exit Function
                    End If
                Next m
            End If
        End If
    Next sItem

    res.Init True
    Set ValidateCheckoutEligibility = res
End Function

Private Function VerifyOwnedBatchInStore( _
    ByVal session As IDaoSession, _
    ByVal username As String, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedBatchToken As String, _
    ByVal nowUtc As Date, _
    ByVal enforceEffectiveExpiry As Boolean _
) As AppResult
    Dim res As New AppResult
    Dim expectedBatchText As String
    expectedBatchText = JoinStudiesHash(orderedStudies)

    Dim readRes As AppResult
    Set readRes = session.ReadColumnLocksBySheetAndStudies(sheetName, orderedStudies)
    If Not readRes.IsSuccess Then
        Set VerifyOwnedBatchInStore = readRes
        Exit Function
    End If

    Dim foundLocks As Collection
    Set foundLocks = readRes.Payload
    If foundLocks.Count <> orderedStudies.Count Then
        res.Init False, "BatchMemberMissing", "One or more LeaseBatch members are missing from database.", , "ConflictOrBusy"
        Set VerifyOwnedBatchInStore = res
        Exit Function
    End If

    Dim commonExpiry As Date
    Dim firstSet As Boolean
    Dim rec As ColumnLockRecord
    For Each rec In foundLocks
        If rec.IsCorrupt Then
            res.Init False, "CorruptColumnLock", "ColumnLock record '" & rec.StudyName & "' is corrupt.", , "UnknownOutcome"
            Set VerifyOwnedBatchInStore = res
            Exit Function
        End If
        If StrComp(rec.Token, expectedBatchToken, vbBinaryCompare) <> 0 Then
            res.Init False, "BatchTokenInvalidated", "Token invalidated or taken over for column '" & rec.StudyName & "'.", , "ConflictOrBusy"
            Set VerifyOwnedBatchInStore = res
            Exit Function
        End If
        If Not UserIdentity.IsSameUser(rec.Username, username) Then
            res.Init False, "BatchOwnerMismatch", "Column '" & rec.StudyName & "' owner mismatch.", , "ConflictOrBusy"
            Set VerifyOwnedBatchInStore = res
            Exit Function
        End If
        If StrComp(rec.BatchColumns, expectedBatchText, vbTextCompare) <> 0 Then
            res.Init False, "BatchColumnsMismatch", "BatchColumns mismatch on column '" & rec.StudyName & "'.", , "UnknownOutcome"
            Set VerifyOwnedBatchInStore = res
            Exit Function
        End If
        If Not firstSet Then
            commonExpiry = rec.LeaseExpiresAtUtc
            firstSet = True
        ElseIf DateDiff("s", commonExpiry, rec.LeaseExpiresAtUtc) <> 0 Then
            res.Init False, "MixedBatchExpiry", "LeaseBatch members have inconsistent expiration timestamps.", , "UnknownOutcome"
            Set VerifyOwnedBatchInStore = res
            Exit Function
        End If

        If enforceEffectiveExpiry Then
            Dim actRes As AppResult
            Set actRes = UtcClock.IsColumnLeaseActive(nowUtc, rec.LeaseExpiresAtUtc)
            If Not actRes.IsSuccess Then
                Set VerifyOwnedBatchInStore = actRes
                Exit Function
            End If
            If Not CBool(actRes.Payload) Then
                res.Init False, "LeaseExpired", "Column lease has passed EffectiveExpiryAt (LeaseExpiresAtUtc + 5 min).", , "ConflictOrBusy"
                Set VerifyOwnedBatchInStore = res
                Exit Function
            End If
        End If
    Next rec

    res.Init True, "", "", foundLocks
    Set VerifyOwnedBatchInStore = res
End Function

Private Function DisambiguateCheckoutCommitUnknown( _
    ByVal session As IDaoSession, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedRecords As Collection, _
    ByVal expectedBatchToken As String, _
    ByVal expectedGateToken As String, _
    ByVal commitMsg As String _
) As AppResult
    Dim res As New AppResult
    Dim gRes As AppResult
    Dim cRes As AppResult
    Set gRes = session.ReadGateRecord()
    Set cRes = session.ReadColumnLocksBySheetAndStudies(sheetName, orderedStudies)

    If Not gRes.IsSuccess Or Not cRes.IsSuccess Then
        res.Init False, "CheckoutOutcomeUnknown", "CommitTrans failed and readback is unavailable (" & commitMsg & ").", , "RecoveryRequired"
        Set DisambiguateCheckoutCommitUnknown = res
        Exit Function
    End If

    Dim locks As Collection
    Set locks = cRes.Payload

    ' Case A: Full batch matches expected token and Gate was atomically deleted -> confirmed committed
    If gRes.Payload Is Nothing And AllRecordsMatchToken(locks, orderedStudies, expectedBatchToken) Then
        res.Init True, "CommittedAfterUnknownResponse", "Checkout committed in database after uncertain CommitTrans response.", locks
        Set DisambiguateCheckoutCommitUnknown = res
        Exit Function
    End If

    ' Case B: No records written for our token and our Gate is still intact -> confirmed not committed
    If Not gRes.Payload Is Nothing Then
        Dim g As GateRecord
        Set g = gRes.Payload
        If Not g.IsCorrupt And StrComp(g.GateToken, expectedGateToken, vbBinaryCompare) = 0 And _
           NoRecordsHaveToken(locks, expectedBatchToken) Then
            res.Init False, "CheckoutRolledBackAfterUnknown", "CommitTrans failed (" & commitMsg & "); readback confirms batch was not written.", , "ConflictOrBusy"
            Set DisambiguateCheckoutCommitUnknown = res
            Exit Function
        End If
    End If

    ' Case C: Partial write, mismatched state, or missing Gate -> RecoveryRequired
    res.Init False, "CheckoutRecoveryRequired", "Partial or inconsistent state after uncertain CommitTrans (" & commitMsg & "); manual recovery required.", , "RecoveryRequired"
    Set DisambiguateCheckoutCommitUnknown = res
End Function

Private Function DisambiguateRenewCommitUnknown( _
    ByVal session As IDaoSession, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedBatchToken As String, _
    ByVal oldExpiresUtc As Date, _
    ByVal requestedExpiresUtc As Date, _
    ByVal expectedGateToken As String, _
    ByVal commitMsg As String _
) As AppResult
    Dim res As New AppResult
    Dim gRes As AppResult
    Dim cRes As AppResult
    Set gRes = session.ReadGateRecord()
    Set cRes = session.ReadColumnLocksBySheetAndStudies(sheetName, orderedStudies)

    If Not gRes.IsSuccess Or Not cRes.IsSuccess Then
        res.Init False, "RenewOutcomeUnknown", "Renew CommitTrans uncertain and readback unavailable (" & commitMsg & ").", , "RecoveryRequired"
        Set DisambiguateRenewCommitUnknown = res
        Exit Function
    End If

    Dim locks As Collection
    Set locks = cRes.Payload

    ' Q-16 Branch 1: Full batch matches requested new expiry and Gate deleted -> return new DB records for display,
    ' while signaling IsSuccess=False + ErrorCode="RenewReportedFailedButPersisted" so UI still reports Renew failed.
    If gRes.Payload Is Nothing And AllRecordsMatchTokenAndExpiry(locks, orderedStudies, expectedBatchToken, requestedExpiresUtc) Then
        res.Init False, "RenewPersistedAfterUnknownResponse", "Renew failed/uncertain response (" & commitMsg & "), but database readback confirms new expiration was applied.", locks, "UnknownOutcome"
        Set DisambiguateRenewCommitUnknown = res
        Exit Function
    End If

    ' Q-16 Branch 2: Full batch still holds old expiry and our Gate is intact -> not renewed
    If Not gRes.Payload Is Nothing Then
        Dim g As GateRecord
        Set g = gRes.Payload
        If Not g.IsCorrupt And StrComp(g.GateToken, expectedGateToken, vbBinaryCompare) = 0 And _
           AllRecordsMatchTokenAndExpiry(locks, orderedStudies, expectedBatchToken, oldExpiresUtc) Then
            res.Init False, "RenewNotAppliedAfterUnknown", "Renew failed (" & commitMsg & "); database still holds prior expiration.", , "ConflictOrBusy"
            Set DisambiguateRenewCommitUnknown = res
            Exit Function
        End If
    End If

    res.Init False, "RenewRecoveryRequired", "Mixed or unreadable state after Renew CommitTrans failure (" & commitMsg & "); manual recovery required.", , "RecoveryRequired"
    Set DisambiguateRenewCommitUnknown = res
End Function

Private Function DisambiguateReleaseCommitUnknown( _
    ByVal session As IDaoSession, _
    ByVal sheetName As String, _
    ByVal orderedStudies As Collection, _
    ByVal expectedBatchToken As String, _
    ByVal expectedGateToken As String, _
    ByVal commitMsg As String _
) As AppResult
    Dim res As New AppResult
    Dim gRes As AppResult
    Dim cRes As AppResult
    Set gRes = session.ReadGateRecord()
    Set cRes = session.ReadColumnLocksBySheetAndStudies(sheetName, orderedStudies)

    If Not gRes.IsSuccess Or Not cRes.IsSuccess Then
        res.Init False, "ReleaseOutcomeUnknown", "Release CommitTrans uncertain and readback unavailable (" & commitMsg & ").", , "RecoveryRequired"
        Set DisambiguateReleaseCommitUnknown = res
        Exit Function
    End If

    Dim locks As Collection
    Set locks = cRes.Payload

    If gRes.Payload Is Nothing And NoRecordsHaveToken(locks, expectedBatchToken) Then
        res.Init True, "ReleasedAfterUnknownResponse", "Release confirmed via database readback."
        Set DisambiguateReleaseCommitUnknown = res
        Exit Function
    End If

    res.Init False, "ReleaseRecoveryRequired", "Release CommitTrans uncertain (" & commitMsg & "); locks/Gate not confirmed cleared.", , "RecoveryRequired"
    Set DisambiguateReleaseCommitUnknown = res
End Function

Private Function FindLockByStudy(ByVal locks As Collection, ByVal studyName As String) As ColumnLockRecord
    Dim rec As ColumnLockRecord
    For Each rec In locks
        If StrComp(rec.StudyName, studyName, vbTextCompare) = 0 Then
            Set FindLockByStudy = rec
            Exit Function
        End If
    Next rec
    Set FindLockByStudy = Nothing
End Function

Private Function CollectionContainsStudy(ByVal items As Collection, ByVal studyName As String) As Boolean
    Dim item As Variant
    For Each item In items
        If StrComp(CStr(item), studyName, vbTextCompare) = 0 Then
            CollectionContainsStudy = True
            Exit Function
        End If
    Next item
End Function

Private Function JoinStudiesHash(ByVal orderedStudies As Collection) As String
    Dim arr() As String
    ReDim arr(0 To orderedStudies.Count - 1)
    Dim i As Long
    For i = 1 To orderedStudies.Count
        arr(i - 1) = CStr(orderedStudies(i))
    Next i
    JoinStudiesHash = Join(arr, "#")
End Function

Private Function AllRecordsMatchToken(ByVal locks As Collection, ByVal orderedStudies As Collection, ByVal expectedToken As String) As Boolean
    If locks.Count <> orderedStudies.Count Then Exit Function
    Dim rec As ColumnLockRecord
    For Each rec In locks
        If rec.IsCorrupt Or StrComp(rec.Token, expectedToken, vbBinaryCompare) <> 0 Then Exit Function
    Next rec
    AllRecordsMatchToken = True
End Function

Private Function AllRecordsMatchTokenAndExpiry(ByVal locks As Collection, ByVal orderedStudies As Collection, ByVal expectedToken As String, ByVal expectedExpiry As Date) As Boolean
    If locks.Count <> orderedStudies.Count Then Exit Function
    Dim rec As ColumnLockRecord
    For Each rec In locks
        If rec.IsCorrupt Or StrComp(rec.Token, expectedToken, vbBinaryCompare) <> 0 Then Exit Function
        If DateDiff("s", expectedExpiry, rec.LeaseExpiresAtUtc) <> 0 Then Exit Function
    Next rec
    AllRecordsMatchTokenAndExpiry = True
End Function

Private Function NoRecordsHaveToken(ByVal locks As Collection, ByVal unexpectedToken As String) As Boolean
    Dim rec As ColumnLockRecord
    For Each rec In locks
        If StrComp(rec.Token, unexpectedToken, vbBinaryCompare) = 0 Then Exit Function
    Next rec
    NoRecordsHaveToken = True
End Function
