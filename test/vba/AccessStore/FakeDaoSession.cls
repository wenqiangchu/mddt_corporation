VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeDaoSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IDaoSession

' In-memory transactional store + fault injector for deterministic BC-02-* testing.
Public Gate As GateRecord
Public StructureLock As StructureLockRecord
Public ColumnLocks As Collection

' Staged working copy during active transaction
Private mTxActive As Boolean
Private mStagedGate As GateRecord
Private mStagedStruct As StructureLockRecord
Private mStagedCols As Collection

' Fault injection controls
Public FailOpenCode As String
Public FailOpenMessage As String
Public FailSchemaCode As String
Public FailSchemaMessage As String
Public FailBeginTransMessage As String
Public FailCommitMode As String ' "", "LeaveUncommitted", "CommitThenFail", "PartialFirstWriteThenFail", "PartialAndCorruptReadback"
Public FailReadGateMessage As String
Public FailReadStructMessage As String
Public FailReadColsMessage As String
Public FailReadbackAfterCommitFail As Boolean
Public InjectLockOnRescanAfterInsert As ColumnLockRecord

Private mCommitTriggered As Boolean

Private Sub Class_Initialize()
    Set ColumnLocks = New Collection
End Sub

Public Sub ResetAll()
    Set Gate = Nothing
    Set StructureLock = Nothing
    Set ColumnLocks = New Collection
    mTxActive = False
    FailOpenCode = ""
    FailOpenMessage = ""
    FailSchemaCode = ""
    FailSchemaMessage = ""
    FailBeginTransMessage = ""
    FailCommitMode = ""
    FailReadGateMessage = ""
    FailReadStructMessage = ""
    FailReadColsMessage = ""
    FailReadbackAfterCommitFail = False
    Set InjectLockOnRescanAfterInsert = Nothing
    mCommitTriggered = False
End Sub

Public Function OpenConnection(ByVal dbPath As String, ByVal readOnlyMode As Boolean) As AppResult
    Dim res As New AppResult
    mCommitTriggered = False
    If Len(FailOpenCode) > 0 Then
        res.Init False, FailOpenCode, FailOpenMessage, , "AccessDeniedOrMissing"
        Set OpenConnection = res
        Exit Function
    End If
    res.Init True
    Set OpenConnection = res
End Function

Public Sub CloseConnection()
    If mTxActive Then
        RollbackTransaction
    End If
End Sub

Public Function ValidateFixedSchema() As AppResult
    Dim res As New AppResult
    If Len(FailSchemaCode) > 0 Then
        res.Init False, FailSchemaCode, FailSchemaMessage, , "AccessDeniedOrMissing"
        Set ValidateFixedSchema = res
        Exit Function
    End If
    res.Init True
    Set ValidateFixedSchema = res
End Function

Public Function BeginTransaction() As AppResult
    Dim res As New AppResult
    If Len(FailBeginTransMessage) > 0 Then
        res.Init False, "BeginTransFailed", FailBeginTransMessage, , "AccessDeniedOrMissing"
        Set BeginTransaction = res
        Exit Function
    End If

    If Gate Is Nothing Then
        Set mStagedGate = Nothing
    Else
        Set mStagedGate = Gate.Clone()
    End If
    If StructureLock Is Nothing Then
        Set mStagedStruct = Nothing
    Else
        Set mStagedStruct = StructureLock.Clone()
    End If
    Set mStagedCols = CloneColCollection(ColumnLocks)
    mTxActive = True
    res.Init True
    Set BeginTransaction = res
End Function

Public Function CommitTransaction() As AppResult
    Dim res As New AppResult
    mCommitTriggered = True

    Select Case FailCommitMode
        Case "LeaveUncommitted"
            ' Commit failed before persisting anything; readback sees pre-tx store
            mTxActive = False
            res.Init False, "CommitOutcomeUnknown", "Simulated network drop before commit persisted.", , "UnknownOutcome"
            Set CommitTransaction = res
            Exit Function

        Case "CommitThenFail"
            ' Changes actually persisted in DB, but client got CommitTrans error (Q-11 / Q-16)
            ApplyStagedToCommitted
            mTxActive = False
            res.Init False, "CommitOutcomeUnknown", "Simulated CommitTrans disconnect after server persisted.", , "UnknownOutcome"
            Set CommitTransaction = res
            Exit Function

        Case "PartialFirstWriteThenFail"
            ' Only first staged column lock written, Gate remains -> partial/inconsistent
            If mStagedCols.Count > 0 Then
                Dim firstOnly As New Collection
                firstOnly.Add mStagedCols(1).Clone()
                Set ColumnLocks = firstOnly
            End If
            mTxActive = False
            res.Init False, "CommitOutcomeUnknown", "Simulated partial write on CommitTrans.", , "UnknownOutcome"
            Set CommitTransaction = res
            Exit Function
    End Select

    ApplyStagedToCommitted
    mTxActive = False
    res.Init True
    Set CommitTransaction = res
End Function

Public Function RollbackTransaction() As AppResult
    Dim res As New AppResult
    Set mStagedGate = Nothing
    Set mStagedStruct = Nothing
    Set mStagedCols = Nothing
    mTxActive = False
    res.Init True
    Set RollbackTransaction = res
End Function

Public Function ReadGateRecord() As AppResult
    Dim res As New AppResult
    If (mCommitTriggered And FailReadbackAfterCommitFail) Or Len(FailReadGateMessage) > 0 Then
        res.Init False, "GateReadError", IIf(Len(FailReadGateMessage) > 0, FailReadGateMessage, "Simulated readback failure"), , "UnknownOutcome"
        Set ReadGateRecord = res
        Exit Function
    End If
    Dim src As GateRecord
    If mTxActive Then Set src = mStagedGate Else Set src = Gate
    If src Is Nothing Then
        res.Init True, "", "", Nothing
    Else
        res.Init True, "", "", src.Clone()
    End If
    Set ReadGateRecord = res
End Function

Public Function ReadStructureLockRecord() As AppResult
    Dim res As New AppResult
    If (mCommitTriggered And FailReadbackAfterCommitFail) Or Len(FailReadStructMessage) > 0 Then
        res.Init False, "StructureLockReadError", IIf(Len(FailReadStructMessage) > 0, FailReadStructMessage, "Simulated readback failure"), , "UnknownOutcome"
        Set ReadStructureLockRecord = res
        Exit Function
    End If
    Dim src As StructureLockRecord
    If mTxActive Then Set src = mStagedStruct Else Set src = StructureLock
    If src Is Nothing Then
        res.Init True, "", "", Nothing
    Else
        res.Init True, "", "", src.Clone()
    End If
    Set ReadStructureLockRecord = res
End Function

Public Function ReadAllColumnLocks() As AppResult
    Dim res As New AppResult
    If (mCommitTriggered And FailReadbackAfterCommitFail) Or Len(FailReadColsMessage) > 0 Then
        res.Init False, "ColumnLocksReadError", IIf(Len(FailReadColsMessage) > 0, FailReadColsMessage, "Simulated readback failure"), , "UnknownOutcome"
        Set ReadAllColumnLocks = res
        Exit Function
    End If
    Dim src As Collection
    If mTxActive Then Set src = mStagedCols Else Set src = ColumnLocks
    res.Init True, "", "", CloneColCollection(src)
    Set ReadAllColumnLocks = res
End Function

Public Function ReadColumnLocksBySheetAndStudies(ByVal sheetName As String, ByVal studyNames As Collection) As AppResult
    Dim allRes As AppResult
    Set allRes = ReadAllColumnLocks()
    If Not allRes.IsSuccess Then
        Set ReadColumnLocksBySheetAndStudies = allRes
        Exit Function
    End If
    Dim matched As New Collection
    Dim rec As ColumnLockRecord
    For Each rec In allRes.Payload
        If StrComp(rec.SheetName, sheetName, vbTextCompare) = 0 Then
            If ContainsCi(studyNames, rec.StudyName) Then
                matched.Add rec
            End If
        End If
    Next rec
    Dim res As New AppResult
    res.Init True, "", "", matched
    Set ReadColumnLocksBySheetAndStudies = res
End Function

Public Function InsertGateRecord(ByVal gateRec As GateRecord) As AppResult
    Dim res As New AppResult
    If Not mStagedGate Is Nothing Then
        res.Init False, "GateBusy", "WorkbookGate already present.", , "ConflictOrBusy"
        Set InsertGateRecord = res
        Exit Function
    End If
    Set mStagedGate = gateRec.Clone()
    res.Init True
    Set InsertGateRecord = res
End Function

Public Function UpdateGateStage(ByVal expectedGateToken As String, ByVal newStage As String) As AppResult
    Dim res As New AppResult
    If mStagedGate Is Nothing Then
        res.Init False, "GateTokenMismatch", "No Gate to update.", , "ConflictOrBusy"
        Set UpdateGateStage = res
        Exit Function
    End If
    If StrComp(mStagedGate.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        res.Init False, "GateTokenMismatch", "GateToken mismatch.", , "ConflictOrBusy"
        Set UpdateGateStage = res
        Exit Function
    End If
    mStagedGate.Stage = newStage
    res.Init True
    Set UpdateGateStage = res
End Function

Public Function DeleteGateRecordByToken(ByVal expectedGateToken As String) As AppResult
    Dim res As New AppResult
    If mStagedGate Is Nothing Then
        res.Init False, "GateTokenMismatch", "Gate missing on delete.", , "ConflictOrBusy"
        Set DeleteGateRecordByToken = res
        Exit Function
    End If
    If StrComp(mStagedGate.GateToken, expectedGateToken, vbBinaryCompare) <> 0 Then
        res.Init False, "GateTokenMismatch", "GateToken mismatch on delete.", , "ConflictOrBusy"
        Set DeleteGateRecordByToken = res
        Exit Function
    End If
    Set mStagedGate = Nothing
    res.Init True
    Set DeleteGateRecordByToken = res
End Function

Public Function UpsertColumnLockRecord(ByVal lockRec As ColumnLockRecord) As AppResult
    Dim res As New AppResult
    Dim i As Long
    For i = mStagedCols.Count To 1 Step -1
        Dim cur As ColumnLockRecord
        Set cur = mStagedCols(i)
        If StrComp(cur.SheetName, lockRec.SheetName, vbTextCompare) = 0 And _
           StrComp(cur.StudyName, lockRec.StudyName, vbTextCompare) = 0 Then
            mStagedCols.Remove i
            Exit For
        End If
    Next i
    mStagedCols.Add lockRec.Clone()
    res.Init True
    Set UpsertColumnLockRecord = res
End Function

Public Function DeleteColumnLockRecord(ByVal sheetName As String, ByVal studyName As String, ByVal expectedToken As String) As AppResult
    Dim res As New AppResult
    Dim i As Long
    For i = mStagedCols.Count To 1 Step -1
        Dim cur As ColumnLockRecord
        Set cur = mStagedCols(i)
        If StrComp(cur.SheetName, sheetName, vbTextCompare) = 0 And _
           StrComp(cur.StudyName, studyName, vbTextCompare) = 0 And _
           StrComp(cur.Token, expectedToken, vbBinaryCompare) = 0 Then
            mStagedCols.Remove i
            res.Init True
            Set DeleteColumnLockRecord = res
            Exit Function
        End If
    Next i
    res.Init False, "ColumnLockMismatch", "ColumnLock missing or Token mismatch.", , "ConflictOrBusy"
    Set DeleteColumnLockRecord = res
End Function

Public Function InsertStructureLockRecord(ByVal structRec As StructureLockRecord) As AppResult
    Dim res As New AppResult
    If Not mStagedStruct Is Nothing Then
        res.Init False, "StructureLockExists", "StructureLock already exists.", , "ConflictOrBusy"
        Set InsertStructureLockRecord = res
        Exit Function
    End If
    Set mStagedStruct = structRec.Clone()
    ' Optional concurrency hook: simulate concurrent ColumnLock detected during rescan inside LOCK tx
    If Not InjectLockOnRescanAfterInsert Is Nothing Then
        mStagedCols.Add InjectLockOnRescanAfterInsert.Clone()
    End If
    res.Init True
    Set InsertStructureLockRecord = res
End Function

Public Function DeleteStructureLockRecord(ByVal expectedOwner As String) As AppResult
    Dim res As New AppResult
    If mStagedStruct Is Nothing Or Not UserIdentity.IsSameUser(mStagedStruct.Username, expectedOwner) Then
        res.Init False, "StructureLockMismatch", "StructureLock missing or owner mismatch.", , "ConflictOrBusy"
        Set DeleteStructureLockRecord = res
        Exit Function
    End If
    Set mStagedStruct = Nothing
    res.Init True
    Set DeleteStructureLockRecord = res
End Function

Private Sub ApplyStagedToCommitted()
    If mStagedGate Is Nothing Then Set Gate = Nothing Else Set Gate = mStagedGate.Clone()
    If mStagedStruct Is Nothing Then Set StructureLock = Nothing Else Set StructureLock = mStagedStruct.Clone()
    Set ColumnLocks = CloneColCollection(mStagedCols)
End Sub

Private Function CloneColCollection(ByVal src As Collection) As Collection
    Dim copy As New Collection
    If Not src Is Nothing Then
        Dim idx As Long
        For idx = 1 To src.Count
            Dim item As ColumnLockRecord
            Set item = src(idx)
            copy.Add item.Clone()
        Next idx
    End If
    Set CloneColCollection = copy
End Function

Private Function ContainsCi(ByVal items As Collection, ByVal candidate As String) As Boolean
    Dim item As Variant
    For Each item In items
        If StrComp(CStr(item), candidate, vbTextCompare) = 0 Then
            ContainsCi = True
            Exit Function
        End If
    Next item
End Function

' Interface forwards
Private Function IDaoSession_OpenConnection(ByVal dbPath As String, ByVal readOnlyMode As Boolean) As AppResult: Set IDaoSession_OpenConnection = OpenConnection(dbPath, readOnlyMode): End Function
Private Sub IDaoSession_CloseConnection(): CloseConnection: End Sub
Private Function IDaoSession_ValidateFixedSchema() As AppResult: Set IDaoSession_ValidateFixedSchema = ValidateFixedSchema(): End Function
Private Function IDaoSession_BeginTransaction() As AppResult: Set IDaoSession_BeginTransaction = BeginTransaction(): End Function
Private Function IDaoSession_CommitTransaction() As AppResult: Set IDaoSession_CommitTransaction = CommitTransaction(): End Function
Private Function IDaoSession_RollbackTransaction() As AppResult: Set IDaoSession_RollbackTransaction = RollbackTransaction(): End Function
Private Function IDaoSession_ReadGateRecord() As AppResult: Set IDaoSession_ReadGateRecord = ReadGateRecord(): End Function
Private Function IDaoSession_ReadStructureLockRecord() As AppResult: Set IDaoSession_ReadStructureLockRecord = ReadStructureLockRecord(): End Function
Private Function IDaoSession_ReadAllColumnLocks() As AppResult: Set IDaoSession_ReadAllColumnLocks = ReadAllColumnLocks(): End Function
Private Function IDaoSession_ReadColumnLocksBySheetAndStudies(ByVal sheetName As String, ByVal studyNames As Collection) As AppResult: Set IDaoSession_ReadColumnLocksBySheetAndStudies = ReadColumnLocksBySheetAndStudies(sheetName, studyNames): End Function
Private Function IDaoSession_InsertGateRecord(ByVal gateRec As GateRecord) As AppResult: Set IDaoSession_InsertGateRecord = InsertGateRecord(gateRec): End Function
Private Function IDaoSession_UpdateGateStage(ByVal expectedGateToken As String, ByVal newStage As String) As AppResult: Set IDaoSession_UpdateGateStage = UpdateGateStage(expectedGateToken, newStage): End Function
Private Function IDaoSession_DeleteGateRecordByToken(ByVal expectedGateToken As String) As AppResult: Set IDaoSession_DeleteGateRecordByToken = DeleteGateRecordByToken(expectedGateToken): End Function
Private Function IDaoSession_UpsertColumnLockRecord(ByVal lockRec As ColumnLockRecord) As AppResult: Set IDaoSession_UpsertColumnLockRecord = UpsertColumnLockRecord(lockRec): End Function
Private Function IDaoSession_DeleteColumnLockRecord(ByVal sheetName As String, ByVal studyName As String, ByVal expectedToken As String) As AppResult: Set IDaoSession_DeleteColumnLockRecord = DeleteColumnLockRecord(sheetName, studyName, expectedToken): End Function
Private Function IDaoSession_InsertStructureLockRecord(ByVal structRec As StructureLockRecord) As AppResult: Set IDaoSession_InsertStructureLockRecord = InsertStructureLockRecord(structRec): End Function
Private Function IDaoSession_DeleteStructureLockRecord(ByVal expectedOwner As String) As AppResult: Set IDaoSession_DeleteStructureLockRecord = DeleteStructureLockRecord(expectedOwner): End Function
