Attribute VB_Name = "Phase02Tests"
Option Explicit

Public Sub RunPhase02Tests()
    TestBc02_01_DbMissingOrUnreachable
    TestBc02_02_SchemaMismatchOrCorrupt
    TestBc02_03_UncAndDriveDbPathDerivation
    TestBc02_04_GateAcquireSuccess
    TestBc02_05_GateBusyDoesNotQueueOrOverwrite
    TestBc02_06_GateRecoveryRequiredOrCorruptBlocks
    TestBc02_07_GateConditionalReleaseMatch
    TestBc02_08_GateConditionalReleaseMismatchRefuses
    TestBc02_09_GateStageTransitions
    TestBc02_10_MultiColumnCheckoutAndDeleteGateAtomic
    TestBc02_11_MixedOccupancyRollbackAllOrNothing
    TestBc02_12_CorruptMemberOrStructureLockRejectsBatch
    TestBc02_13_SameUserFullBatchTakeover
    TestBc02_14_ExpiredSingleColumnReacquire
    TestBc02_15_GraceBoundary4m59sActive
    TestBc02_16_GraceBoundary5m00sExpired
    TestBc02_17_ReleaseMemberMissingOrTokenChanged
    TestBc02_18_RenewUpdatesAllMembersAndDeletesGate
    TestBc02_19_BeginTransFailRollbackReleasesGate
    TestBc02_20_Q11CommitUnknownFullHit
    TestBc02_21_Q11CommitUnknownNoBatchGateIntact
    TestBc02_22_Q11CommitUnknownPartialOrUnreadable
    TestBc02_23_Q16RenewUnknownNewExpiryPersisted
    TestBc02_24_Q16RenewUnknownOldExpiryIntact
    TestBc02_25_ReleaseUnknownReadbackConfirmed
    TestBc02_26_ScanInventoryMixedPriority
    TestBc02_27_ScanExpiredColumnLockNonBlocking
    TestBc02_28_LockTxConcurrentBlockRollsBack
    TestBc02_29_LockTxSuccessDeletesGateInSameTx
    TestBc02_30_UnlockClearedUnknownAndUnauthorized
    TestBc02_31_UnlockCaseInsensitiveOwnerMatch
    TestBc02_32_BlankTemplateResetInvalidatesOldTokens
End Sub

Private Function MakeClock(ByVal isoUtc As String) As FakeTimeProvider
    Dim tp As New FakeTimeProvider
    tp.SetUtcNowIso isoUtc
    Set MakeClock = tp
End Function

Private Function MakeStudies(ParamArray items() As Variant) As Collection
    Dim col As New Collection
    Dim i As Long
    For i = LBound(items) To UBound(items)
        col.Add CStr(items(i))
    Next i
    Set MakeStudies = col
End Function

Private Function MakeColLock( _
    ByVal sheet As String, _
    ByVal study As String, _
    ByVal user As String, _
    ByVal tok As String, _
    ByVal startIso As String, _
    ByVal expIso As String, _
    ByVal batchCols As String _
) As ColumnLockRecord
    Dim rec As New ColumnLockRecord
    rec.SheetName = sheet
    rec.StudyName = study
    rec.Username = user
    rec.Token = tok
    rec.LeaseStartedAtIso = startIso
    rec.LeaseStartedAtUtc = CDate(UtcClock.ParseIsoUtc(startIso).Payload)
    rec.LeaseExpiresAtIso = expIso
    rec.LeaseExpiresAtUtc = CDate(UtcClock.ParseIsoUtc(expIso).Payload)
    rec.BatchColumns = batchCols
    Set MakeColLock = rec
End Function

Private Sub TestBc02_01_DbMissingOrUnreachable()
    TestAssert.BeginCase "BC-02-01", "Missing or unreachable database fails closed and never implies no-locks"
    Dim probe As New FakeFileSystemProbe
    probe.SetPathState "\\srv\share\history\mddtlock\MDDT.xlsx\mddtlock.accdb", "Missing"

    Dim loc As New AccessDbLocator
    Dim resMiss As AppResult
    Set resMiss = loc.GetExistingAccessDbPath("\\srv\share\MDDT.xlsx", probe)
    TestAssert.AssertFalse resMiss.IsSuccess, "Missing DB must fail"
    TestAssert.AssertEqualString "DbMissing", resMiss.ErrorCode, "Expected DbMissing"

    probe.SetPathState "Z:\meta\history\mddtlock\MDDT.xlsx\mddtlock.accdb", "", "AccessDenied", "Permission denied"
    Dim resDenied As AppResult
    Set resDenied = loc.GetExistingAccessDbPath("Z:\meta\MDDT.xlsx", probe)
    TestAssert.AssertFalse resDenied.IsSuccess, "Unreachable DB must fail"
    TestAssert.AssertEqualString "AccessDeniedOrMissing", resDenied.ErrorCategory, "Expected AccessDeniedOrMissing"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_02_SchemaMismatchOrCorrupt()
    TestAssert.BeginCase "BC-02-02", "Schema missing table/column/index fails closed without creating tables"
    Dim dao As New FakeDaoSession
    dao.FailSchemaCode = "SchemaMissingTable"
    dao.FailSchemaMessage = "Required Access table 'WorkbookGate' is missing."

    Dim gateSvc As New WorkbookGateService
    Dim res As AppResult
    Set res = gateSvc.AcquireGate(dao, "C:\dummy\mddtlock.accdb", "alice", "StartEditing")
    TestAssert.AssertFalse res.IsSuccess, "Schema mismatch must fail closed"
    TestAssert.AssertEqualString "SchemaMissingTable", res.ErrorCode, "Expected SchemaMissingTable"
    TestAssert.AssertTrue dao.Gate Is Nothing, "Must not mutate Gate on schema failure"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_03_UncAndDriveDbPathDerivation()
    TestAssert.BeginCase "BC-02-03", "Derive mddtlock.accdb path accurately for UNC and mapped drive paths"
    Dim loc As New AccessDbLocator
    Dim rUnc As AppResult
    Set rUnc = loc.ResolveDbPath("\\fileserver\team\MDDT_Main.xlsx")
    TestAssert.AssertTrue rUnc.IsSuccess, "UNC derivation should succeed"
    TestAssert.AssertEqualString "\\fileserver\team\history\mddtlock\MDDT_Main.xlsx\mddtlock.accdb", CStr(rUnc.Payload), "UNC DB path mismatch"

    Dim rDrv As AppResult
    Set rDrv = loc.ResolveDbPath("Z:\meta\MDDT.xlsm")
    TestAssert.AssertTrue rDrv.IsSuccess, "Drive derivation should succeed"
    TestAssert.AssertEqualString "Z:\meta\history\mddtlock\MDDT.xlsm\mddtlock.accdb", CStr(rDrv.Payload), "Drive DB path mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_04_GateAcquireSuccess()
    TestAssert.BeginCase "BC-02-04", "Acquire free WorkbookGate persists Owner, GateToken, OperationKind, Active stage, CreatedAtUtc"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService

    Dim res As AppResult
    Set res = gateSvc.AcquireGate(dao, "db", "alice", "Submit", tp, "gate-001")
    TestAssert.AssertTrue res.IsSuccess, "Free gate acquisition should succeed"
    TestAssert.AssertFalse dao.Gate Is Nothing, "Gate must be persisted"
    TestAssert.AssertEqualString "alice", dao.Gate.Owner, "Owner mismatch"
    TestAssert.AssertEqualString "gate-001", dao.Gate.GateToken, "GateToken mismatch"
    TestAssert.AssertEqualString "Submit", dao.Gate.OperationKind, "OperationKind mismatch"
    TestAssert.AssertEqualString "Active", dao.Gate.Stage, "Stage must start as Active"
    TestAssert.AssertEqualString "2026-11-28T10:00:00Z", dao.Gate.CreatedAtIso, "CreatedAtUtc mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_05_GateBusyDoesNotQueueOrOverwrite()
    TestAssert.BeginCase "BC-02-05", "Busy Gate returns ConflictOrBusy with holder details and never overwrites"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "bob", "StartEditing", tp, "gate-bob"

    Dim res As AppResult
    Set res = gateSvc.AcquireGate(dao, "db", "alice", "Submit", tp, "gate-alice")
    TestAssert.AssertFalse res.IsSuccess, "Busy gate must refuse"
    TestAssert.AssertEqualString "GateBusy", res.ErrorCode, "Expected GateBusy"
    TestAssert.AssertEqualString "ConflictOrBusy", res.ErrorCategory, "Expected ConflictOrBusy"
    TestAssert.AssertTrue InStr(1, res.ErrorMessage, "bob", vbTextCompare) > 0, "Diagnostic must mention holder bob"
    TestAssert.AssertEqualString "gate-bob", dao.Gate.GateToken, "Existing GateToken must not be overwritten"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_06_GateRecoveryRequiredOrCorruptBlocks()
    TestAssert.BeginCase "BC-02-06", "Gate in RecoveryRequired/RemoteSaveStarted or corrupt blocks new operations"
    Dim dao As New FakeDaoSession
    Dim gateSvc As New WorkbookGateService
    Dim g As New GateRecord
    g.Owner = "bob": g.GateToken = "g-1": g.OperationKind = "Submit": g.Stage = "RemoteSaveStarted": g.CreatedAtIso = "2026-11-28T09:00:00Z": g.CreatedAtUtc = CDate(UtcClock.ParseIsoUtc(g.CreatedAtIso).Payload)
    Set dao.Gate = g

    Dim r1 As AppResult
    Set r1 = gateSvc.AcquireGate(dao, "db", "alice", "StartEditing")
    TestAssert.AssertFalse r1.IsSuccess, "RemoteSaveStarted gate must block"
    TestAssert.AssertEqualString "RecoveryRequired", r1.ErrorCategory, "Expected RecoveryRequired category"

    g.Stage = "Active": g.IsCorrupt = True: g.CorruptReason = "bad timestamp"
    Dim r2 As AppResult
    Set r2 = gateSvc.AcquireGate(dao, "db", "alice", "StartEditing")
    TestAssert.AssertFalse r2.IsSuccess, "Corrupt gate must block"
    TestAssert.AssertEqualString "RecoveryRequired", r2.ErrorCategory, "Expected RecoveryRequired for corrupt gate"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_07_GateConditionalReleaseMatch()
    TestAssert.BeginCase "BC-02-07", "ConditionalReleaseGate deletes Active gate when GateToken matches"
    Dim dao As New FakeDaoSession
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", MakeClock("2026-11-28T10:00:00Z"), "gate-match"

    Dim relRes As AppResult
    Set relRes = gateSvc.ConditionalReleaseGate(dao, "db", "gate-match")
    TestAssert.AssertTrue relRes.IsSuccess, "Matching active gate release must succeed"
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate must be deleted"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_08_GateConditionalReleaseMismatchRefuses()
    TestAssert.BeginCase "BC-02-08", "ConditionalReleaseGate refuses when GateToken mismatches or stage is RecoveryRequired"
    Dim dao As New FakeDaoSession
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "bob", "Submit", MakeClock("2026-11-28T10:00:00Z"), "gate-bob"

    Dim rMis As AppResult
    Set rMis = gateSvc.ConditionalReleaseGate(dao, "db", "gate-old-alice")
    TestAssert.AssertFalse rMis.IsSuccess, "Mismatched token must refuse"
    TestAssert.AssertEqualString "GateTokenMismatch", rMis.ErrorCode, "Expected GateTokenMismatch"
    TestAssert.AssertFalse dao.Gate Is Nothing, "Bob's gate must remain intact"

    gateSvc.TransitionGateStage dao, "db", "gate-bob", "RemoteSaveStarted"
    Dim rStage As AppResult
    Set rStage = gateSvc.ConditionalReleaseGate(dao, "db", "gate-bob")
    TestAssert.AssertFalse rStage.IsSuccess, "Must not conditionally release RemoteSaveStarted gate"
    TestAssert.AssertEqualString "RecoveryRequired", rStage.ErrorCategory, "Expected RecoveryRequired"
    TestAssert.AssertFalse dao.Gate Is Nothing, "RemoteSaveStarted gate must stay for recovery"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_09_GateStageTransitions()
    TestAssert.BeginCase "BC-02-09", "Gate stage transitions through RemoteSaveStarted, RemoteCommittedCleanupPending, RecoveryRequired"
    Dim dao As New FakeDaoSession
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Submit", MakeClock("2026-11-28T10:00:00Z"), "g-st"

    Dim r1 As AppResult: Set r1 = gateSvc.TransitionGateStage(dao, "db", "g-st", "RemoteSaveStarted")
    TestAssert.AssertTrue r1.IsSuccess, "Transition to RemoteSaveStarted should succeed"
    TestAssert.AssertEqualString "RemoteSaveStarted", dao.Gate.Stage, "Stage mismatch"

    Dim r2 As AppResult: Set r2 = gateSvc.TransitionGateStage(dao, "db", "g-st", "RemoteCommittedCleanupPending")
    TestAssert.AssertTrue r2.IsSuccess, "Transition to RemoteCommittedCleanupPending should succeed"
    TestAssert.AssertEqualString "RemoteCommittedCleanupPending", dao.Gate.Stage, "Stage mismatch"

    Dim r3 As AppResult: Set r3 = gateSvc.TransitionGateStage(dao, "db", "g-st", "RecoveryRequired")
    TestAssert.AssertTrue r3.IsSuccess, "Transition to RecoveryRequired should succeed"
    TestAssert.AssertEqualString "RecoveryRequired", dao.Gate.Stage, "Stage mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_10_MultiColumnCheckoutAndDeleteGateAtomic()
    TestAssert.BeginCase "BC-02-10", "Multi-column checkout writes full LeaseBatch and deletes Gate in same DAO tx"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-co"

    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "StudySheet", MakeStudies("AMG01", "AMG02"), 30, "g-co", tp, "tok-1")

    TestAssert.AssertTrue res.IsSuccess, "Multi-column checkout should succeed: " & res.ErrorMessage
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate must be atomically deleted in same tx"
    TestAssert.AssertEqualLong 2, dao.ColumnLocks.Count, "Expected 2 ColumnLock rows"
    TestAssert.AssertEqualString "tok-1", dao.ColumnLocks(1).Token, "Token 1 mismatch"
    TestAssert.AssertEqualString "tok-1", dao.ColumnLocks(2).Token, "Token 2 mismatch"
    TestAssert.AssertEqualString "AMG01#AMG02", dao.ColumnLocks(1).BatchColumns, "BatchColumns mismatch"
    TestAssert.AssertEqualString "2026-11-28T10:30:00Z", dao.ColumnLocks(1).LeaseExpiresAtIso, "Expiry mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_11_MixedOccupancyRollbackAllOrNothing()
    TestAssert.BeginCase "BC-02-11", "If 1 of 2 selected columns is held by another user, entire batch fails with 0 new locks"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG02", "bob", "tok-bob", "2026-11-28T09:50:00Z", "2026-11-28T10:20:00Z", "AMG02")

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-mix"

    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01", "AMG02"), 30, "g-mix", tp, "tok-alice")

    TestAssert.AssertFalse res.IsSuccess, "Mixed occupancy must fail all-or-none"
    TestAssert.AssertEqualString "ColumnLockedByOther", res.ErrorCode, "Expected ColumnLockedByOther"
    TestAssert.AssertEqualLong 1, dao.ColumnLocks.Count, "AMG01 must NOT be partially locked"
    TestAssert.AssertEqualString "tok-bob", dao.ColumnLocks(1).Token, "Bob's lock must remain untouched"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_12_CorruptMemberOrStructureLockRejectsBatch()
    TestAssert.BeginCase "BC-02-12", "Corrupt column lock or active StructureLock rejects entire batch checkout"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-stblk"

    Dim sl As New StructureLockRecord
    sl.Username = "wg_owner": sl.LeaseStartedAtIso = "2026-11-28T09:00:00Z": sl.LeaseExpiresAtIso = "2026-11-28T09:10:00Z"
    Set dao.StructureLock = sl

    Dim batchSvc As New LeaseBatchService
    Dim rStruct As AppResult
    Set rStruct = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-stblk", tp)
    TestAssert.AssertFalse rStruct.IsSuccess, "Expired StructureLock still blocks checkout"
    TestAssert.AssertEqualString "BlockedByStructureLock", rStruct.ErrorCode, "Expected BlockedByStructureLock"

    Set dao.StructureLock = Nothing
    Dim badCol As ColumnLockRecord: Set badCol = MakeColLock("S1", "AMG01", "alice", "tok", "2026-11-28T09:00:00Z", "2026-11-28T09:30:00Z", "AMG01")
    badCol.IsCorrupt = True: badCol.CorruptReason = "bad UTC"
    dao.ColumnLocks.Add badCol
    Dim rCorrupt As AppResult
    Set rCorrupt = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-stblk", tp)
    TestAssert.AssertFalse rCorrupt.IsSuccess, "Corrupt ColumnLock must reject checkout"
    TestAssert.AssertEqualString "CorruptColumnLock", rCorrupt.ErrorCode, "Expected CorruptColumnLock"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_13_SameUserFullBatchTakeover()
    TestAssert.BeginCase "BC-02-13", "Same-user active batch takeover requires full BatchColumns and rotates Token atomically"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:10:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-old", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG02", "alice", "tok-old", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-tk"
    Dim batchSvc As New LeaseBatchService

    ' Partial selection must be rejected
    Dim rPartial As AppResult
    Set rPartial = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-tk", tp, "tok-new")
    TestAssert.AssertFalse rPartial.IsSuccess, "Partial takeover of active batch must fail"
    TestAssert.AssertEqualString "IncompleteBatchTakeover", rPartial.ErrorCode, "Expected IncompleteBatchTakeover"

    ' Full batch + extra free column takeover rotates entire batch to tok-new
    Dim rFull As AppResult
    Set rFull = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "ALICE", "S1", MakeStudies("AMG01", "AMG02", "AMG03"), 45, "g-tk", tp, "tok-new")
    TestAssert.AssertTrue rFull.IsSuccess, "Full takeover with extra free column should succeed: " & rFull.ErrorMessage
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate must be deleted"
    TestAssert.AssertEqualLong 3, dao.ColumnLocks.Count, "Expected 3 columns in new batch"
    TestAssert.AssertEqualString "tok-new", dao.ColumnLocks(1).Token, "Token 1 rotated"
    TestAssert.AssertEqualString "tok-new", dao.ColumnLocks(2).Token, "Token 2 rotated"
    TestAssert.AssertEqualString "tok-new", dao.ColumnLocks(3).Token, "Token 3 created"
    TestAssert.AssertEqualString "AMG01#AMG02#AMG03", dao.ColumnLocks(1).BatchColumns, "New BatchColumns mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_14_ExpiredSingleColumnReacquire()
    TestAssert.BeginCase "BC-02-14", "Expired column past EffectiveExpiryAt can be reacquired alone without expanding old batch"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:36:00Z") ' > 10:30 + 5m
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "bob", "tok-bob", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG02", "bob", "tok-bob", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-re"
    Dim batchSvc As New LeaseBatchService

    Dim res As AppResult
    Set res = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-re", tp, "tok-alice")
    TestAssert.AssertTrue res.IsSuccess, "Reacquiring single expired column must succeed: " & res.ErrorMessage
    TestAssert.AssertEqualLong 2, dao.ColumnLocks.Count, "Both rows exist (AMG01 updated, AMG02 untouched)"
    ' Verify AMG02 still belongs to bob while AMG01 is alice
    Dim r1 As ColumnLockRecord, r2 As ColumnLockRecord
    Dim rec As ColumnLockRecord
    For Each rec In dao.ColumnLocks
        If rec.StudyName = "AMG01" Then Set r1 = rec
        If rec.StudyName = "AMG02" Then Set r2 = rec
    Next rec
    TestAssert.AssertEqualString "alice", r1.Username, "AMG01 reacquired by alice"
    TestAssert.AssertEqualString "tok-alice", r1.Token, "AMG01 token updated"
    TestAssert.AssertEqualString "bob", r2.Username, "AMG02 remains bob"
    TestAssert.AssertEqualString "tok-bob", r2.Token, "AMG02 token unchanged"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_15_GraceBoundary4m59sActive()
    TestAssert.BeginCase "BC-02-15", "At LeaseExpiresAtUtc + 4m59s, lease blocks other users and allows owner Renew/Submit"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:34:59Z") ' Expiry = 10:30:00, Effective = 10:35:00
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-a", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")

    Dim gateSvc As New WorkbookGateService
    Dim batchSvc As New LeaseBatchService

    ' Another user bob must be blocked
    gateSvc.AcquireGate dao, "db", "bob", "StartEditing", tp, "g-b"
    Dim rOther As AppResult
    Set rOther = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "bob", "S1", MakeStudies("AMG01"), 30, "g-b", tp)
    TestAssert.AssertFalse rOther.IsSuccess, "Bob must be blocked at +4m59s"
    TestAssert.AssertEqualString "ColumnLockedByOther", rOther.ErrorCode, "Expected ColumnLockedByOther"
    gateSvc.ConditionalReleaseGate dao, "db", "g-b"

    ' Owner alice can still verify for Submit
    Dim rSubmitChk As AppResult
    Set rSubmitChk = batchSvc.VerifyBatchOwnedAndActive(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-a", tp)
    TestAssert.AssertTrue rSubmitChk.IsSuccess, "Alice can still Submit at +4m59s"

    ' Owner alice can still Renew
    gateSvc.AcquireGate dao, "db", "alice", "Renew", tp, "g-a"
    Dim rRenew As AppResult
    Set rRenew = batchSvc.RenewBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-a", 30, "g-a", tp)
    TestAssert.AssertTrue rRenew.IsSuccess, "Alice can still Renew at +4m59s: " & rRenew.ErrorMessage
    TestAssert.EndCase
End Sub

Private Sub TestBc02_16_GraceBoundary5m00sExpired()
    TestAssert.BeginCase "BC-02-16", "At LeaseExpiresAtUtc + 5m00s, owner Renew/Submit rejected even if Token unchanged; other user allowed"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:35:00Z") ' Exactly EffectiveExpiryAt
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-a", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")

    Dim gateSvc As New WorkbookGateService
    Dim batchSvc As New LeaseBatchService

    ' Even though Token is unchanged, alice's Submit check and Renew must fail at +5m00s
    Dim rSub As AppResult
    Set rSub = batchSvc.VerifyBatchOwnedAndActive(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-a", tp)
    TestAssert.AssertFalse rSub.IsSuccess, "Alice Submit must be rejected at +5m00s"
    TestAssert.AssertEqualString "LeaseExpired", rSub.ErrorCode, "Expected LeaseExpired"

    gateSvc.AcquireGate dao, "db", "alice", "Renew", tp, "g-ra"
    Dim rRen As AppResult
    Set rRen = batchSvc.RenewBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-a", 30, "g-ra", tp)
    TestAssert.AssertFalse rRen.IsSuccess, "Alice Renew must be rejected at +5m00s"
    TestAssert.AssertEqualString "LeaseExpired", rRen.ErrorCode, "Expected LeaseExpired"
    gateSvc.ConditionalReleaseGate dao, "db", "g-ra"

    ' Other user bob can now acquire
    gateSvc.AcquireGate dao, "db", "bob", "StartEditing", tp, "g-b2"
    Dim rBob As AppResult
    Set rBob = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "bob", "S1", MakeStudies("AMG01"), 30, "g-b2", tp, "tok-bob")
    TestAssert.AssertTrue rBob.IsSuccess, "Bob can acquire at +5m00s: " & rBob.ErrorMessage
    TestAssert.EndCase
End Sub

Private Sub TestBc02_17_ReleaseMemberMissingOrTokenChanged()
    TestAssert.BeginCase "BC-02-17", "ReleaseBatchAndGate refuses entire batch if any member is missing or Token changed"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:05:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG02", "alice", "tok-2", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Abandon", tp, "g-rel"
    Dim batchSvc As New LeaseBatchService

    Dim rTok As AppResult
    Set rTok = batchSvc.ReleaseBatchAndGate(dao, "db", "alice", "S1", MakeStudies("AMG01", "AMG02"), "tok-1", "g-rel", True, tp)
    TestAssert.AssertFalse rTok.IsSuccess, "Release with changed member token must fail"
    TestAssert.AssertEqualString "BatchTokenInvalidated", rTok.ErrorCode, "Expected BatchTokenInvalidated"
    TestAssert.AssertEqualLong 2, dao.ColumnLocks.Count, "Must not delete matching subset AMG01"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_18_RenewUpdatesAllMembersAndDeletesGate()
    TestAssert.BeginCase "BC-02-18", "Renew updates all batch members to identical new expiry, keeps Token, deletes Gate"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:25:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG02", "alice", "tok-1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01#AMG02")

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Renew", tp, "g-rn"
    Dim batchSvc As New LeaseBatchService

    Dim res As AppResult
    Set res = batchSvc.RenewBatch(dao, "db", "alice", "S1", MakeStudies("AMG01", "AMG02"), "tok-1", 40, "g-rn", tp)
    TestAssert.AssertTrue res.IsSuccess, "Renew should succeed: " & res.ErrorMessage
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate must be deleted in same tx"
    TestAssert.AssertEqualString "tok-1", dao.ColumnLocks(1).Token, "Token must stay unchanged"
    TestAssert.AssertEqualString "2026-11-28T11:05:00Z", dao.ColumnLocks(1).LeaseExpiresAtIso, "New expiry 1 mismatch"
    TestAssert.AssertEqualString "2026-11-28T11:05:00Z", dao.ColumnLocks(2).LeaseExpiresAtIso, "New expiry 2 mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_19_BeginTransFailRollbackReleasesGate()
    TestAssert.BeginCase "BC-02-19", "BeginTrans failure lets caller conditionally release Gate cleanly"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-bt"

    dao.FailBeginTransMessage = "Temp disk error before commit"
    Dim batchSvc As New LeaseBatchService
    Dim rCo As AppResult
    Set rCo = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-bt", tp)
    TestAssert.AssertFalse rCo.IsSuccess, "BeginTrans fail must return failure"

    dao.FailBeginTransMessage = ""
    Dim rRel As AppResult
    Set rRel = gateSvc.ConditionalReleaseGate(dao, "db", "g-bt")
    TestAssert.AssertTrue rRel.IsSuccess, "Gate should be safely releasable after pre-commit failure"
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate deleted"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_20_Q11CommitUnknownFullHit()
    TestAssert.BeginCase "BC-02-20", "Q-11 CommitTrans Unknown: full batch present and Gate deleted -> treated as committed"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-q11a"

    dao.FailCommitMode = "CommitThenFail"
    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01", "AMG02"), 30, "g-q11a", tp, "tok-q11a")
    TestAssert.AssertTrue res.IsSuccess, "Full hit + deleted Gate readback should confirm checkout"
    TestAssert.AssertEqualString "CommittedAfterUnknownResponse", res.ErrorCode, "Expected CommittedAfterUnknownResponse info code"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_21_Q11CommitUnknownNoBatchGateIntact()
    TestAssert.BeginCase "BC-02-21", "Q-11 CommitTrans Unknown: no batch written and Gate intact -> rolled back and conditionally releasable"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-q11b"

    dao.FailCommitMode = "LeaveUncommitted"
    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-q11b", tp, "tok-q11b")
    TestAssert.AssertFalse res.IsSuccess, "Uncommitted readback must fail"
    TestAssert.AssertEqualString "CheckoutRolledBackAfterUnknown", res.ErrorCode, "Expected CheckoutRolledBackAfterUnknown"
    TestAssert.AssertEqualLong 0, dao.ColumnLocks.Count, "No locks committed"
    TestAssert.AssertFalse dao.Gate Is Nothing, "Gate still held until conditional release"

    dao.FailCommitMode = ""
    Dim relRes As AppResult
    Set relRes = gateSvc.ConditionalReleaseGate(dao, "db", "g-q11b")
    TestAssert.AssertTrue relRes.IsSuccess, "Conditional release after confirmed non-commit must succeed"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_22_Q11CommitUnknownPartialOrUnreadable()
    TestAssert.BeginCase "BC-02-22", "Q-11 CommitTrans Unknown: partial write or unreadable readback -> RecoveryRequired"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "StartEditing", tp, "g-q11c"

    dao.FailCommitMode = "PartialFirstWriteThenFail"
    Dim batchSvc As New LeaseBatchService
    Dim rPartial As AppResult
    Set rPartial = batchSvc.CheckoutOrTakeoverBatch(dao, "db", "alice", "S1", MakeStudies("AMG01", "AMG02"), 30, "g-q11c", tp, "tok-q11c")
    TestAssert.AssertFalse rPartial.IsSuccess, "Partial write must fail"
    TestAssert.AssertEqualString "RecoveryRequired", rPartial.ErrorCategory, "Expected RecoveryRequired on partial write"

    Dim dao2 As New FakeDaoSession
    gateSvc.AcquireGate dao2, "db", "alice", "StartEditing", tp, "g-q11d"
    dao2.FailCommitMode = "LeaveUncommitted"
    dao2.FailReadbackAfterCommitFail = True
    Dim rUnread As AppResult
    Set rUnread = batchSvc.CheckoutOrTakeoverBatch(dao2, "db", "alice", "S1", MakeStudies("AMG01"), 30, "g-q11d", tp, "tok-q11d")
    TestAssert.AssertFalse rUnread.IsSuccess, "Unreadable readback must fail"
    TestAssert.AssertEqualString "RecoveryRequired", rUnread.ErrorCategory, "Expected RecoveryRequired on unreadable readback"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_23_Q16RenewUnknownNewExpiryPersisted()
    TestAssert.BeginCase "BC-02-23", "Q-16 Renew Unknown: new expiry persisted -> returns DB records for display while still reporting failure"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:25:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Renew", tp, "g-q16a"

    dao.FailCommitMode = "CommitThenFail"
    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.RenewBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-1", 40, "g-q16a", tp)
    TestAssert.AssertFalse res.IsSuccess, "Q-16 must still report Renew failed to UI"
    TestAssert.AssertEqualString "RenewPersistedAfterUnknownResponse", res.ErrorCode, "Expected RenewPersistedAfterUnknownResponse"
    TestAssert.AssertFalse res.Payload Is Nothing, "Must carry refreshed DB records in Payload"
    Dim cols As Collection: Set cols = res.Payload
    TestAssert.AssertEqualString "2026-11-28T11:05:00Z", cols(1).LeaseExpiresAtIso, "Payload must reflect new DB expiry"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_24_Q16RenewUnknownOldExpiryIntact()
    TestAssert.BeginCase "BC-02-24", "Q-16 Renew Unknown: old expiry intact + Gate intact -> not renewed, Gate releasable"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:25:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Renew", tp, "g-q16b"

    dao.FailCommitMode = "LeaveUncommitted"
    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.RenewBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-1", 40, "g-q16b", tp)
    TestAssert.AssertFalse res.IsSuccess, "Renew failed"
    TestAssert.AssertEqualString "RenewNotAppliedAfterUnknown", res.ErrorCode, "Expected RenewNotAppliedAfterUnknown"
    dao.FailCommitMode = ""
    TestAssert.AssertTrue gateSvc.ConditionalReleaseGate(dao, "db", "g-q16b").IsSuccess, "Gate releasable after non-commit"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_25_ReleaseUnknownReadbackConfirmed()
    TestAssert.BeginCase "BC-02-25", "Release CommitTrans Unknown: readback confirms batch & Gate deleted -> success"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:10:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Submit", tp, "g-rel2"

    dao.FailCommitMode = "CommitThenFail"
    Dim batchSvc As New LeaseBatchService
    Dim res As AppResult
    Set res = batchSvc.ReleaseBatchAndGate(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-1", "g-rel2", False, tp)
    TestAssert.AssertTrue res.IsSuccess, "Confirmed deletion on readback must succeed"
    TestAssert.AssertEqualString "ReleasedAfterUnknownResponse", res.ErrorCode, "Expected ReleasedAfterUnknownResponse"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_26_ScanInventoryMixedPriority()
    TestAssert.BeginCase "BC-02-26", "ScanInventory obeys priority RecoveryRequired > Unknown > Not safe > Safe at scan time"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:10:00Z")
    Dim structSvc As New StructureLockService

    ' 1. Active ColumnLock -> Not safe
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "bob", "t1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")
    Dim rNotSafe As AppResult: Set rNotSafe = structSvc.ScanInventory(dao, "db", tp)
    TestAssert.AssertEqualString "Not safe", rNotSafe.Payload.SummaryConclusion, "Expected Not safe"

    ' 2. Add unreadable StructureLock -> Unknown overrides Not safe
    dao.FailReadStructMessage = "Simulated corrupt table"
    Dim rUnk As AppResult: Set rUnk = structSvc.ScanInventory(dao, "db", tp)
    TestAssert.AssertEqualString "Unknown", rUnk.Payload.SummaryConclusion, "Unknown must override Not safe"

    ' 3. Add Gate -> RecoveryRequired overrides Unknown & Not safe
    Dim g As New GateRecord
    g.Owner = "alice": g.GateToken = "g1": g.OperationKind = "Submit": g.Stage = "RemoteSaveStarted": g.CreatedAtIso = "2026-11-28T10:05:00Z": g.CreatedAtUtc = CDate(UtcClock.ParseIsoUtc(g.CreatedAtIso).Payload)
    Set dao.Gate = g
    Dim rRec As AppResult: Set rRec = structSvc.ScanInventory(dao, "db", tp)
    TestAssert.AssertEqualString "RecoveryRequired", rRec.Payload.SummaryConclusion, "RecoveryRequired must override Unknown and Not safe"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_27_ScanExpiredColumnLockNonBlocking()
    TestAssert.BeginCase "BC-02-27", "Expired ColumnLocks appear in inventory report but allow Safe at scan time"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:36:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "bob", "t1", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")

    Dim structSvc As New StructureLockService
    Dim res As AppResult
    Set res = structSvc.ScanInventory(dao, "db", tp)
    TestAssert.AssertTrue res.IsSuccess, "Scan should succeed"
    Dim inv As LockInventory: Set inv = res.Payload
    TestAssert.AssertEqualString "Safe at scan time", inv.SummaryConclusion, "Expired ColumnLock alone must not block LOCK"
    TestAssert.AssertEqualLong 1, inv.ColumnLocks.Count, "Expired ColumnLock must still be reported"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_28_LockTxConcurrentBlockRollsBack()
    TestAssert.BeginCase "BC-02-28", "Q-15 LOCK tx rolls back when rescan sees concurrent active ColumnLock; Gate remains releasable"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "wg_lead", "StructureLock", tp, "g-lk"

    ' Inject concurrent active ColumnLock during rescan after StructureLock insert
    Set dao.InjectLockOnRescanAfterInsert = MakeColLock("S1", "AMG01", "bob", "t-bob", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")

    Dim structSvc As New StructureLockService
    Dim res As AppResult
    Set res = structSvc.AcquireStructureLock(dao, "db", "wg_lead", 60, "g-lk", tp)
    TestAssert.AssertFalse res.IsSuccess, "Rescan block must roll back StructureLock"
    TestAssert.AssertEqualString "ActiveColumnLockBlocks", res.ErrorCode, "Expected ActiveColumnLockBlocks"
    TestAssert.AssertTrue dao.StructureLock Is Nothing, "Rolled-back StructureLock must not persist"
    TestAssert.AssertTrue gateSvc.ConditionalReleaseGate(dao, "db", "g-lk").IsSuccess, "Gate should be releasable after rollback"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_29_LockTxSuccessDeletesGateInSameTx()
    TestAssert.BeginCase "BC-02-29", "Q-15 LOCK tx inserts StructureLock and deletes Gate atomically"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:00:00Z")
    ' Include an expired ColumnLock to verify it does not block inside tx
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "bob", "t1", "2026-11-28T08:00:00Z", "2026-11-28T08:30:00Z", "AMG01")

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "wg_lead", "StructureLock", tp, "g-lk2"

    Dim structSvc As New StructureLockService
    Dim res As AppResult
    Set res = structSvc.AcquireStructureLock(dao, "db", "wg_lead", 180, "g-lk2", tp)
    TestAssert.AssertTrue res.IsSuccess, "LOCK with only expired ColumnLock should succeed: " & res.ErrorMessage
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate must be deleted in same LOCK tx"
    TestAssert.AssertFalse dao.StructureLock Is Nothing, "StructureLock must exist"
    TestAssert.AssertEqualString "2026-11-28T13:00:00Z", dao.StructureLock.LeaseExpiresAtIso, "180m duration (>120m allowed) mismatch"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_30_UnlockClearedUnknownAndUnauthorized()
    TestAssert.BeginCase "BC-02-30", "Q-15 UNLOCK: handles absent, Unknown (retains Gate), and unauthorized owner (retains lock, deletes Gate)"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T11:00:00Z")
    Dim gateSvc As New WorkbookGateService
    Dim structSvc As New StructureLockService

    ' 1. Absent
    gateSvc.AcquireGate dao, "db", "alice", "StructureUnlock", tp, "g-u1"
    Dim rAbs As AppResult: Set rAbs = structSvc.UnlockStructureLock(dao, "db", "alice", "g-u1")
    TestAssert.AssertFalse rAbs.IsSuccess, "Already cleared reports non-success status"
    TestAssert.AssertEqualString "StructureLockAlreadyCleared", rAbs.ErrorCode, "Expected StructureLockAlreadyCleared"
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate cleared when lock already absent"

    ' 2. Unknown read -> retains Gate for RecoveryRequired
    gateSvc.AcquireGate dao, "db", "alice", "StructureUnlock", tp, "g-u2"
    dao.FailReadStructMessage = "Corrupt read"
    Dim rUnk As AppResult: Set rUnk = structSvc.UnlockStructureLock(dao, "db", "alice", "g-u2")
    TestAssert.AssertFalse rUnk.IsSuccess, "Unknown must fail"
    TestAssert.AssertEqualString "RecoveryRequired", rUnk.ErrorCategory, "Expected RecoveryRequired"
    TestAssert.AssertFalse dao.Gate Is Nothing, "Gate must be retained on Unknown"
    dao.FailReadStructMessage = ""
    Set dao.Gate = Nothing

    ' 3. Owner mismatch -> retains StructureLock, deletes Gate
    Dim sl As New StructureLockRecord
    sl.Username = "wg_lead": sl.LeaseStartedAtIso = "2026-11-28T10:00:00Z": sl.LeaseExpiresAtIso = "2026-11-28T10:30:00Z"
    Set dao.StructureLock = sl
    gateSvc.AcquireGate dao, "db", "alice", "StructureUnlock", tp, "g-u3"
    Dim rUnauth As AppResult: Set rUnauth = structSvc.UnlockStructureLock(dao, "db", "alice", "g-u3")
    TestAssert.AssertFalse rUnauth.IsSuccess, "Non-owner must be refused"
    TestAssert.AssertEqualString "StructureUnlockUnauthorized", rUnauth.ErrorCode, "Expected StructureUnlockUnauthorized"
    TestAssert.AssertFalse dao.StructureLock Is Nothing, "StructureLock must NOT be deleted by non-owner"
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate released after unauthorized rejection"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_31_UnlockCaseInsensitiveOwnerMatch()
    TestAssert.BeginCase "BC-02-31", "Q-15 UNLOCK succeeds when current username matches Owner case-insensitively (including expired lock)"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T12:00:00Z")
    Dim sl As New StructureLockRecord
    sl.Username = "WG_Lead": sl.LeaseStartedAtIso = "2026-11-28T10:00:00Z": sl.LeaseExpiresAtIso = "2026-11-28T10:30:00Z"
    Set dao.StructureLock = sl

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "wg_lead", "StructureUnlock", tp, "g-u4"
    Dim structSvc As New StructureLockService

    Dim res As AppResult
    Set res = structSvc.UnlockStructureLock(dao, "db", "wg_lead", "g-u4")
    TestAssert.AssertTrue res.IsSuccess, "Case-insensitive owner match must unlock even when expired: " & res.ErrorMessage
    TestAssert.AssertTrue dao.StructureLock Is Nothing, "StructureLock must be deleted"
    TestAssert.AssertTrue dao.Gate Is Nothing, "Gate must be deleted in same tx"
    TestAssert.EndCase
End Sub

Private Sub TestBc02_32_BlankTemplateResetInvalidatesOldTokens()
    TestAssert.BeginCase "BC-02-32", "Replacing corrupt DB with blank template invalidates all prior session Tokens"
    Dim dao As New FakeDaoSession
    Dim tp As FakeTimeProvider: Set tp = MakeClock("2026-11-28T10:10:00Z")
    dao.ColumnLocks.Add MakeColLock("S1", "AMG01", "alice", "tok-before-reset", "2026-11-28T10:00:00Z", "2026-11-28T10:30:00Z", "AMG01")

    ' Simulate maintenance-window blank template replacement
    dao.ResetAll

    Dim batchSvc As New LeaseBatchService
    Dim rSubmitChk As AppResult
    Set rSubmitChk = batchSvc.VerifyBatchOwnedAndActive(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-before-reset", tp)
    TestAssert.AssertFalse rSubmitChk.IsSuccess, "Old token must be rejected after blank template reset"
    TestAssert.AssertEqualString "BatchMemberMissing", rSubmitChk.ErrorCode, "Expected BatchMemberMissing"

    Dim gateSvc As New WorkbookGateService
    gateSvc.AcquireGate dao, "db", "alice", "Renew", tp, "g-rst"
    Dim rRenew As AppResult
    Set rRenew = batchSvc.RenewBatch(dao, "db", "alice", "S1", MakeStudies("AMG01"), "tok-before-reset", 30, "g-rst", tp)
    TestAssert.AssertFalse rRenew.IsSuccess, "Old token Renew must be rejected after template reset"
    TestAssert.EndCase
End Sub
