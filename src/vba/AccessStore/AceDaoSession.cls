VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AceDaoSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IDaoSession

Private mDbEngine As Object
Private mWorkspace As Object
Private mDb As Object
Private mInTransaction As Boolean

Public Function OpenConnection(ByVal dbPath As String, ByVal readOnlyMode As Boolean) As AppResult
    Dim res As New AppResult
    CloseConnection

    If Len(Trim$(dbPath)) = 0 Then
        res.Init False, "EmptyDbPath", "Access database path is empty.", , "AccessDeniedOrMissing"
        Set OpenConnection = res
        Exit Function
    End If

    On Error GoTo OpenErr
    Set mDbEngine = CreateObject("DAO.DBEngine.120")
    Set mWorkspace = mDbEngine.Workspaces(0)
    ' Exclusive = False, ReadOnly = readOnlyMode
    Set mDb = mWorkspace.OpenDatabase(dbPath, False, readOnlyMode)
    mInTransaction = False

    res.Init True
    Set OpenConnection = res
    Exit Function

OpenErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    Err.Clear
    CloseConnection
    res.Init False, "DaoOpenFailed", "Failed to open Access database '" & dbPath & "' (Err#" & CStr(errNum) & "): " & errDesc, , "AccessDeniedOrMissing"
    Set OpenConnection = res
End Function

Public Sub CloseConnection()
    On Error Resume Next
    If mInTransaction And Not mWorkspace Is Nothing Then
        mWorkspace.Rollback
        mInTransaction = False
    End If
    If Not mDb Is Nothing Then
        mDb.Close
        Set mDb = Nothing
    End If
    Set mWorkspace = Nothing
    Set mDbEngine = Nothing
    Err.Clear
    On Error GoTo 0
End Sub

Public Function ValidateFixedSchema() As AppResult
    Dim validator As New SchemaValidator
    Set ValidateFixedSchema = validator.ValidateOpenDatabase(mDb)
End Function

Public Function BeginTransaction() As AppResult
    Dim res As New AppResult
    If mDb Is Nothing Or mWorkspace Is Nothing Then
        res.Init False, "DbNotOpen", "Database connection is not open.", , "AccessDeniedOrMissing"
        Set BeginTransaction = res
        Exit Function
    End If
    On Error GoTo TxErr
    mWorkspace.BeginTrans
    mInTransaction = True
    res.Init True
    Set BeginTransaction = res
    Exit Function
TxErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "BeginTransFailed", "Failed to start DAO transaction: " & msg, , "AccessDeniedOrMissing"
    Set BeginTransaction = res
End Function

Public Function CommitTransaction() As AppResult
    Dim res As New AppResult
    If Not mInTransaction Or mWorkspace Is Nothing Then
        res.Init False, "NoActiveTransaction", "No active DAO transaction to commit.", , "UnknownOutcome"
        Set CommitTransaction = res
        Exit Function
    End If

    On Error GoTo CommitErr
    ' dbForceOSFlush = 1
    mWorkspace.CommitTrans 1
    mInTransaction = False
    res.Init True
    Set CommitTransaction = res
    Exit Function

CommitErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    Err.Clear
    ' CommitTrans failure cannot prove whether changes were persisted -> UnknownOutcome (Q-11/Q-16).
    mInTransaction = False
    res.Init False, "CommitOutcomeUnknown", "DAO CommitTrans returned error (Err#" & CStr(errNum) & "): " & errDesc, , "UnknownOutcome"
    Set CommitTransaction = res
End Function

Public Function RollbackTransaction() As AppResult
    Dim res As New AppResult
    If Not mInTransaction Or mWorkspace Is Nothing Then
        res.Init True
        Set RollbackTransaction = res
        Exit Function
    End If
    On Error GoTo RbErr
    mWorkspace.Rollback
    mInTransaction = False
    res.Init True
    Set RollbackTransaction = res
    Exit Function
RbErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    mInTransaction = False
    res.Init False, "RollbackFailed", "DAO Rollback failed: " & msg, , "UnknownOutcome"
    Set RollbackTransaction = res
End Function

Public Function ReadGateRecord() As AppResult
    Dim res As New AppResult
    Dim rs As Object
    On Error GoTo ReadErr

    Set rs = mDb.OpenRecordset("SELECT GateKey, Owner, GateToken, OperationKind, Stage, CreatedAtUtc FROM WorkbookGate", 4) ' dbOpenSnapshot
    If rs.EOF Then
        rs.Close
        res.Init True, "", "", Nothing
        Set ReadGateRecord = res
        Exit Function
    End If

    Dim rec As New GateRecord
    rec.Owner = Trim$(NzStr(rs.Fields("Owner").Value))
    rec.GateToken = Trim$(NzStr(rs.Fields("GateToken").Value))
    rec.OperationKind = Trim$(NzStr(rs.Fields("OperationKind").Value))
    rec.Stage = Trim$(NzStr(rs.Fields("Stage").Value))
    rec.CreatedAtIso = Trim$(NzStr(rs.Fields("CreatedAtUtc").Value))

    Dim dtRes As AppResult
    Set dtRes = UtcClock.ParseIsoUtc(rec.CreatedAtIso)
    If Len(rec.Owner) = 0 Or Len(rec.GateToken) = 0 Or Len(rec.OperationKind) = 0 Or Len(rec.Stage) = 0 Or Not dtRes.IsSuccess Then
        rec.IsCorrupt = True
        rec.CorruptReason = "WorkbookGate row has missing field or invalid CreatedAtUtc."
    Else
        rec.CreatedAtUtc = CDate(dtRes.Payload)
    End If

    rs.MoveNext
    If Not rs.EOF Then
        rec.IsCorrupt = True
        rec.CorruptReason = "Multiple WorkbookGate rows exist."
    End If
    rs.Close

    res.Init True, "", "", rec
    Set ReadGateRecord = res
    Exit Function

ReadErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    res.Init False, "GateReadError", "Failed reading WorkbookGate: " & msg, , "UnknownOutcome"
    Set ReadGateRecord = res
End Function

Public Function ReadStructureLockRecord() As AppResult
    Dim res As New AppResult
    Dim rs As Object
    On Error GoTo ReadErr

    Set rs = mDb.OpenRecordset("SELECT LockKey, Username, LeaseStartedAtUtc, LeaseExpiresAtUtc FROM StructureLocks", 4)
    If rs.EOF Then
        rs.Close
        res.Init True, "", "", Nothing
        Set ReadStructureLockRecord = res
        Exit Function
    End If

    Dim rec As New StructureLockRecord
    rec.Username = Trim$(NzStr(rs.Fields("Username").Value))
    rec.LeaseStartedAtIso = Trim$(NzStr(rs.Fields("LeaseStartedAtUtc").Value))
    rec.LeaseExpiresAtIso = Trim$(NzStr(rs.Fields("LeaseExpiresAtUtc").Value))

    Dim sRes As AppResult, eRes As AppResult
    Set sRes = UtcClock.ParseIsoUtc(rec.LeaseStartedAtIso)
    Set eRes = UtcClock.ParseIsoUtc(rec.LeaseExpiresAtIso)
    If Len(rec.Username) = 0 Or Not sRes.IsSuccess Or Not eRes.IsSuccess Then
        rec.IsCorrupt = True
        rec.CorruptReason = "StructureLocks row has missing Username or invalid UTC timestamp."
    Else
        rec.LeaseStartedAtUtc = CDate(sRes.Payload)
        rec.LeaseExpiresAtUtc = CDate(eRes.Payload)
    End If

    rs.MoveNext
    If Not rs.EOF Then
        rec.IsCorrupt = True
        rec.CorruptReason = "Multiple StructureLocks rows exist."
    End If
    rs.Close

    res.Init True, "", "", rec
    Set ReadStructureLockRecord = res
    Exit Function

ReadErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    res.Init False, "StructureLockReadError", "Failed reading StructureLocks: " & msg, , "UnknownOutcome"
    Set ReadStructureLockRecord = res
End Function

Public Function ReadAllColumnLocks() As AppResult
    Dim res As New AppResult
    Dim items As New Collection
    Dim rs As Object
    On Error GoTo ReadErr

    Set rs = mDb.OpenRecordset("SELECT SheetName, StudyName, Username, Token, LeaseStartedAtUtc, LeaseExpiresAtUtc, BatchColumns FROM ColumnLocks", 4)
    Do While Not rs.EOF
        items.Add HydrateColumnLock(rs)
        rs.MoveNext
    Loop
    rs.Close

    res.Init True, "", "", items
    Set ReadAllColumnLocks = res
    Exit Function

ReadErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    res.Init False, "ColumnLocksReadError", "Failed reading ColumnLocks: " & msg, , "UnknownOutcome"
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
            If ContainsCaseInsensitive(studyNames, rec.StudyName) Then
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
    On Error GoTo WriteErr

    Dim sql As String
    sql = "INSERT INTO WorkbookGate (GateKey, Owner, GateToken, OperationKind, Stage, CreatedAtUtc) VALUES (1, " & _
          SqlStr(gateRec.Owner) & ", " & _
          SqlStr(gateRec.GateToken) & ", " & _
          SqlStr(gateRec.OperationKind) & ", " & _
          SqlStr(gateRec.Stage) & ", " & _
          SqlStr(UtcClock.FormatIsoUtc(gateRec.CreatedAtUtc)) & ")"
    mDb.Execute sql, 128 ' dbFailOnError

    res.Init True
    Set InsertGateRecord = res
    Exit Function

WriteErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    Err.Clear
    ' 3022 = Duplicate key / PK violation -> Gate Busy
    If errNum = 3022 Then
        res.Init False, "GateBusy", "WorkbookGate is currently held by another operation.", , "ConflictOrBusy"
    Else
        res.Init False, "GateInsertFailed", "Failed inserting WorkbookGate (Err#" & CStr(errNum) & "): " & errDesc, , "UnknownOutcome"
    End If
    Set InsertGateRecord = res
End Function

Public Function UpdateGateStage(ByVal expectedGateToken As String, ByVal newStage As String) As AppResult
    Dim res As New AppResult
    On Error GoTo WriteErr

    Dim sql As String
    sql = "UPDATE WorkbookGate SET Stage = " & SqlStr(newStage) & _
          " WHERE GateKey = 1 AND GateToken = " & SqlStr(expectedGateToken)
    mDb.Execute sql, 128

    If mDb.RecordsAffected <> 1 Then
        res.Init False, "GateTokenMismatch", "WorkbookGate token no longer matches this operation.", , "ConflictOrBusy"
        Set UpdateGateStage = res
        Exit Function
    End If

    res.Init True
    Set UpdateGateStage = res
    Exit Function

WriteErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "GateStageUpdateFailed", "Failed updating WorkbookGate stage: " & msg, , "UnknownOutcome"
    Set UpdateGateStage = res
End Function

Public Function DeleteGateRecordByToken(ByVal expectedGateToken As String) As AppResult
    Dim res As New AppResult
    On Error GoTo WriteErr

    Dim sql As String
    sql = "DELETE FROM WorkbookGate WHERE GateKey = 1 AND GateToken = " & SqlStr(expectedGateToken)
    mDb.Execute sql, 128

    If mDb.RecordsAffected <> 1 Then
        res.Init False, "GateTokenMismatch", "WorkbookGate record missing or GateToken mismatch during release.", , "ConflictOrBusy"
        Set DeleteGateRecordByToken = res
        Exit Function
    End If

    res.Init True
    Set DeleteGateRecordByToken = res
    Exit Function

WriteErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "GateDeleteFailed", "Failed deleting WorkbookGate: " & msg, , "UnknownOutcome"
    Set DeleteGateRecordByToken = res
End Function

Public Function UpsertColumnLockRecord(ByVal lockRec As ColumnLockRecord) As AppResult
    Dim res As New AppResult
    On Error GoTo WriteErr

    Dim delSql As String
    delSql = "DELETE FROM ColumnLocks WHERE SheetName = " & SqlStr(lockRec.SheetName) & _
             " AND StudyName = " & SqlStr(lockRec.StudyName)
    mDb.Execute delSql, 128

    Dim insSql As String
    insSql = "INSERT INTO ColumnLocks (SheetName, StudyName, Username, Token, LeaseStartedAtUtc, LeaseExpiresAtUtc, BatchColumns) VALUES (" & _
             SqlStr(lockRec.SheetName) & ", " & _
             SqlStr(lockRec.StudyName) & ", " & _
             SqlStr(lockRec.Username) & ", " & _
             SqlStr(lockRec.Token) & ", " & _
             SqlStr(UtcClock.FormatIsoUtc(lockRec.LeaseStartedAtUtc)) & ", " & _
             SqlStr(UtcClock.FormatIsoUtc(lockRec.LeaseExpiresAtUtc)) & ", " & _
             SqlStr(lockRec.BatchColumns) & ")"
    mDb.Execute insSql, 128

    res.Init True
    Set UpsertColumnLockRecord = res
    Exit Function

WriteErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "ColumnLockWriteFailed", "Failed writing ColumnLock record: " & msg, , "AccessDeniedOrMissing"
    Set UpsertColumnLockRecord = res
End Function

Public Function DeleteColumnLockRecord(ByVal sheetName As String, ByVal studyName As String, ByVal expectedToken As String) As AppResult
    Dim res As New AppResult
    On Error GoTo WriteErr

    Dim sql As String
    sql = "DELETE FROM ColumnLocks WHERE SheetName = " & SqlStr(sheetName) & _
          " AND StudyName = " & SqlStr(studyName) & _
          " AND Token = " & SqlStr(expectedToken)
    mDb.Execute sql, 128

    If mDb.RecordsAffected <> 1 Then
        res.Init False, "ColumnLockMismatch", "ColumnLock missing or Token mismatch for '" & sheetName & ":" & studyName & "'.", , "ConflictOrBusy"
        Set DeleteColumnLockRecord = res
        Exit Function
    End If

    res.Init True
    Set DeleteColumnLockRecord = res
    Exit Function

WriteErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "ColumnLockDeleteFailed", "Failed deleting ColumnLock record: " & msg, , "AccessDeniedOrMissing"
    Set DeleteColumnLockRecord = res
End Function

Public Function InsertStructureLockRecord(ByVal structRec As StructureLockRecord) As AppResult
    Dim res As New AppResult
    On Error GoTo WriteErr

    Dim sql As String
    sql = "INSERT INTO StructureLocks (LockKey, Username, LeaseStartedAtUtc, LeaseExpiresAtUtc) VALUES (1, " & _
          SqlStr(structRec.Username) & ", " & _
          SqlStr(UtcClock.FormatIsoUtc(structRec.LeaseStartedAtUtc)) & ", " & _
          SqlStr(UtcClock.FormatIsoUtc(structRec.LeaseExpiresAtUtc)) & ")"
    mDb.Execute sql, 128

    res.Init True
    Set InsertStructureLockRecord = res
    Exit Function

WriteErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    Err.Clear
    If errNum = 3022 Then
        res.Init False, "StructureLockExists", "StructureLock already exists.", , "ConflictOrBusy"
    Else
        res.Init False, "StructureLockInsertFailed", "Failed inserting StructureLock: " & errDesc, , "AccessDeniedOrMissing"
    End If
    Set InsertStructureLockRecord = res
End Function

Public Function DeleteStructureLockRecord(ByVal expectedOwner As String) As AppResult
    Dim res As New AppResult
    On Error GoTo WriteErr

    Dim sql As String
    sql = "DELETE FROM StructureLocks WHERE LockKey = 1 AND LCase(Username) = " & SqlStr(LCase$(expectedOwner))
    mDb.Execute sql, 128

    If mDb.RecordsAffected <> 1 Then
        res.Init False, "StructureLockMismatch", "StructureLock missing or owner mismatch during unlock.", , "ConflictOrBusy"
        Set DeleteStructureLockRecord = res
        Exit Function
    End If

    res.Init True
    Set DeleteStructureLockRecord = res
    Exit Function

WriteErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "StructureLockDeleteFailed", "Failed deleting StructureLock: " & msg, , "AccessDeniedOrMissing"
    Set DeleteStructureLockRecord = res
End Function

Private Function HydrateColumnLock(ByVal rs As Object) As ColumnLockRecord
    Dim rec As New ColumnLockRecord
    rec.SheetName = Trim$(NzStr(rs.Fields("SheetName").Value))
    rec.StudyName = Trim$(NzStr(rs.Fields("StudyName").Value))
    rec.Username = Trim$(NzStr(rs.Fields("Username").Value))
    rec.Token = Trim$(NzStr(rs.Fields("Token").Value))
    rec.LeaseStartedAtIso = Trim$(NzStr(rs.Fields("LeaseStartedAtUtc").Value))
    rec.LeaseExpiresAtIso = Trim$(NzStr(rs.Fields("LeaseExpiresAtUtc").Value))
    rec.BatchColumns = Trim$(NzStr(rs.Fields("BatchColumns").Value))

    Dim sRes As AppResult, eRes As AppResult
    Set sRes = UtcClock.ParseIsoUtc(rec.LeaseStartedAtIso)
    Set eRes = UtcClock.ParseIsoUtc(rec.LeaseExpiresAtIso)

    If Len(rec.SheetName) = 0 Or Len(rec.StudyName) = 0 Or Len(rec.Username) = 0 Or _
       Len(rec.Token) = 0 Or Len(rec.BatchColumns) = 0 Or Not sRes.IsSuccess Or Not eRes.IsSuccess Then
        rec.IsCorrupt = True
        rec.CorruptReason = "ColumnLock record has missing field or invalid UTC timestamp."
    Else
        rec.LeaseStartedAtUtc = CDate(sRes.Payload)
        rec.LeaseExpiresAtUtc = CDate(eRes.Payload)
    End If

    Set HydrateColumnLock = rec
End Function

Private Function ContainsCaseInsensitive(ByVal items As Collection, ByVal candidate As String) As Boolean
    Dim item As Variant
    For Each item In items
        If StrComp(CStr(item), candidate, vbTextCompare) = 0 Then
            ContainsCaseInsensitive = True
            Exit Function
        End If
    Next item
End Function

Private Function SqlStr(ByVal val As String) As String
    SqlStr = "'" & Replace(val, "'", "''") & "'"
End Function

Private Function NzStr(ByVal val As Variant) As String
    If IsNull(val) Or IsEmpty(val) Then
        NzStr = ""
    Else
        NzStr = CStr(val)
    End If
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
