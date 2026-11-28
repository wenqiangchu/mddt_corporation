VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DaoDatabaseClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Encapsulates DAO Database connection and transaction execution
Private mDbPath As String

Public Sub Initialize(ByVal dbPath As String)
    mDbPath = dbPath
End Sub

Public Function OpenDatabase() As Object
    Dim dbEngine As Object
    Set dbEngine = CreateObject("DAO.DBEngine.120")
    Set OpenDatabase = dbEngine.OpenDatabase(mDbPath, False, False)
End Function

' Execute a query or command within a transaction
Public Function ExecuteInTransaction(ByVal sql As String) As AppResult
    Dim res As New AppResult
    Dim dbEngine As Object
    Dim db As Object
    On Error GoTo ErrHandler
    
    Set dbEngine = CreateObject("DAO.DBEngine.120")
    Set db = dbEngine.OpenDatabase(mDbPath, False, False)
    
    db.BeginTrans
    db.Execute sql, 128 ' dbFailOnError
    db.CommitTrans 1     ' dbForceOSFlush
    db.Close
    
    res.Init True
    Set ExecuteInTransaction = res
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not db Is Nothing Then
        db.Rollback
        db.Close
    End If
    res.Init False, "DaoTransactionFailed", Err.Description
    Set ExecuteInTransaction = res
End Function
