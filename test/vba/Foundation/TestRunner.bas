Attribute VB_Name = "TestRunner"
Option Explicit

Public Function RunAllTests(Optional ByVal reportPath As String = vbNullString) As String
    TestAssert.ResetSuite
    Phase01Tests.RunPhase01Tests
    Phase02Tests.RunPhase02Tests
    RunAllTests = TestAssert.FinalizeAndWriteReport(reportPath)
End Function

Public Function RunPhase01Only(Optional ByVal reportPath As String = vbNullString) As String
    TestAssert.ResetSuite
    Phase01Tests.RunPhase01Tests
    RunPhase01Only = TestAssert.FinalizeAndWriteReport(reportPath)
End Function

Public Function RunPhase02Only(Optional ByVal reportPath As String = vbNullString) As String
    If Len(reportPath) > 0 Then TestAssert.SetTracePath reportPath & ".trace.txt"
    TestAssert.ResetSuite
    Phase02Tests.RunPhase02Tests
    RunPhase02Only = TestAssert.FinalizeAndWriteReport(reportPath)
End Function

' Q-03 real AceDaoSession smoke test on an isolated temporary copy of assets/templates/mddtlock.accdb
Public Function RunQ03RealDaoSmoke(ByVal tempAccdbPath As String, Optional ByVal reportPath As String = vbNullString) As String
    TestAssert.ResetSuite

    TestAssert.BeginCase "Q03-01", "AceDaoSession opens blank .accdb, validates fixed schema, executes Gate+Batch+Rollback/Commit cleanly"
    On Error GoTo SmokeErr

    Dim dao As New AceDaoSession
    Dim gateSvc As New WorkbookGateService
    Dim batchSvc As New LeaseBatchService
    Dim structSvc As New StructureLockService

    ' 1. Validate schema & AcquireGate on real .accdb
    Dim gRes As AppResult
    Set gRes = gateSvc.AcquireGate(dao, tempAccdbPath, "q03_user", "StartEditing")
    TestAssert.AssertTrue gRes.IsSuccess, "AcquireGate on real .accdb failed: " & gRes.ErrorMessage
    Dim gTok As String
    If gRes.IsSuccess Then gTok = gRes.Payload.GateToken

    ' 2. Checkout 2 columns + delete Gate in single real ACE DAO transaction
    Dim cols As New Collection
    cols.Add "AMG01"
    cols.Add "AMG02"
    Dim coRes As AppResult
    Set coRes = batchSvc.CheckoutOrTakeoverBatch(dao, tempAccdbPath, "q03_user", "MainSheet", cols, 30, gTok)
    TestAssert.AssertTrue coRes.IsSuccess, "Real DAO CheckoutOrTakeoverBatch failed: " & coRes.ErrorMessage
    Dim batchTok As String
    If coRes.IsSuccess Then batchTok = coRes.Payload(1).Token

    ' 3. ScanInventory sees Not safe while active
    Dim scan1 As AppResult
    Set scan1 = structSvc.ScanInventory(dao, tempAccdbPath)
    TestAssert.AssertTrue scan1.IsSuccess, "ScanInventory 1 failed: " & scan1.ErrorMessage
    If scan1.IsSuccess Then
        TestAssert.AssertEqualString "Not safe", scan1.Payload.SummaryConclusion, "Expected Not safe with active locks"
        TestAssert.AssertEqualLong 2, scan1.Payload.ColumnLocks.Count, "Expected 2 persisted ColumnLocks"
    End If

    ' 4. Test real DAO Rollback leaves state untouched
    Dim openRes As AppResult
    Set openRes = dao.OpenConnection(tempAccdbPath, False)
    TestAssert.AssertTrue openRes.IsSuccess, "OpenConnection failed: " & openRes.ErrorMessage
    TestAssert.AssertTrue dao.BeginTransaction().IsSuccess, "BeginTransaction failed"
    Dim badStruct As New StructureLockRecord
    badStruct.Username = "q03_user"
    badStruct.LeaseStartedAtUtc = UtcClock.GetSystemUtcNow()
    badStruct.LeaseExpiresAtUtc = DateAdd("n", 10, badStruct.LeaseStartedAtUtc)
    TestAssert.AssertTrue dao.InsertStructureLockRecord(badStruct).IsSuccess, "Insert inside tx failed"
    TestAssert.AssertTrue dao.RollbackTransaction().IsSuccess, "Rollback failed"
    Dim rbRead As AppResult: Set rbRead = dao.ReadStructureLockRecord()
    TestAssert.AssertTrue rbRead.IsSuccess And (rbRead.Payload Is Nothing), "Rollback must leave StructureLocks empty"
    dao.CloseConnection

    ' 5. Release batch cleanly
    Dim gRes2 As AppResult
    Set gRes2 = gateSvc.AcquireGate(dao, tempAccdbPath, "q03_user", "Abandon")
    TestAssert.AssertTrue gRes2.IsSuccess, "AcquireGate 2 failed: " & gRes2.ErrorMessage
    Dim relRes As AppResult
    Set relRes = batchSvc.ReleaseBatchAndGate(dao, tempAccdbPath, "q03_user", "MainSheet", cols, batchTok, gRes2.Payload.GateToken)
    TestAssert.AssertTrue relRes.IsSuccess, "ReleaseBatchAndGate failed: " & relRes.ErrorMessage

    Dim scan2 As AppResult
    Set scan2 = structSvc.ScanInventory(dao, tempAccdbPath)
    TestAssert.AssertTrue scan2.IsSuccess, "ScanInventory 2 failed: " & scan2.ErrorMessage
    If scan2.IsSuccess Then
        TestAssert.AssertEqualString "Safe at scan time", scan2.Payload.SummaryConclusion, "Expected Safe at scan time after full release"
        TestAssert.AssertEqualLong 0, scan2.Payload.ColumnLocks.Count, "Expected 0 ColumnLocks after release"
    End If

    TestAssert.EndCase
    RunQ03RealDaoSmoke = TestAssert.FinalizeAndWriteReport(reportPath)
    Exit Function

SmokeErr:
    TestAssert.FailUnexpectedError "Q03-01"
    TestAssert.EndCase
    RunQ03RealDaoSmoke = TestAssert.FinalizeAndWriteReport(reportPath)
End Function
