VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IDaoSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Abstraction over a single Access database connection and transaction boundary.
' Allows deterministic fault injection (BeginTrans failure, CommitTrans Unknown,
' Rollback failure, partial write, readback failure) without requiring DAO files in unit tests.

Public Function OpenConnection(ByVal dbPath As String, ByVal readOnlyMode As Boolean) As AppResult
End Function

Public Sub CloseConnection()
End Sub

Public Function ValidateFixedSchema() As AppResult
End Function

Public Function BeginTransaction() As AppResult
End Function

Public Function CommitTransaction() As AppResult
    ' Returns AppResult with IsSuccess=True on confirmed commit.
    ' On Commit failure/disconnect, ErrorCategory MUST be "UnknownOutcome".
End Function

Public Function RollbackTransaction() As AppResult
End Function

' Read operations
Public Function ReadGateRecord() As AppResult
    ' Payload: GateRecord (when present) or Nothing (when empty)
End Function

Public Function ReadStructureLockRecord() As AppResult
    ' Payload: StructureLockRecord (when present) or Nothing (when empty)
End Function

Public Function ReadAllColumnLocks() As AppResult
    ' Payload: Collection of ColumnLockRecord
End Function

Public Function ReadColumnLocksBySheetAndStudies(ByVal sheetName As String, ByVal studyNames As Collection) As AppResult
    ' Payload: Collection of ColumnLockRecord matching requested sheet and studies
End Function

' Write operations (invoked inside active BeginTransaction..CommitTransaction)
Public Function InsertGateRecord(ByVal gateRec As GateRecord) As AppResult
End Function

Public Function UpdateGateStage(ByVal expectedGateToken As String, ByVal newStage As String) As AppResult
    ' Fails with ConflictOrBusy / NotMatched if GateToken no longer matches.
End Function

Public Function DeleteGateRecordByToken(ByVal expectedGateToken As String) As AppResult
    ' Deletes iff GateKey=1 and GateToken=expectedGateToken; fails if 0 rows affected.
End Function

Public Function UpsertColumnLockRecord(ByVal lockRec As ColumnLockRecord) As AppResult
End Function

Public Function DeleteColumnLockRecord(ByVal sheetName As String, ByVal studyName As String, ByVal expectedToken As String) As AppResult
End Function

Public Function InsertStructureLockRecord(ByVal structRec As StructureLockRecord) As AppResult
End Function

Public Function DeleteStructureLockRecord(ByVal expectedOwner As String) As AppResult
End Function
