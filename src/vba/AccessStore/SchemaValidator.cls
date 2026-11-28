VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SchemaValidator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Fixed schema validator for mddtlock.accdb
' Required tables: ColumnLocks, WorkbookGate, StructureLocks
Public Function ValidateSchema(ByVal dbPath As String) As AppResult
    Dim res As New AppResult
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(dbPath) Then
        res.Init False, "DbNotFound", "Access database file not found: " & dbPath
        Set ValidateSchema = res
        Exit Function
    End If
    
    On Error GoTo ErrHandler
    Dim dbEngine As Object
    Set dbEngine = CreateObject("DAO.DBEngine.120")
    Dim db As Object
    Set db = dbEngine.OpenDatabase(dbPath, False, True) ' ReadOnly
    
    Dim tbls As Object
    Set tbls = db.TableDefs
    
    Dim hasColumnLocks As Boolean, hasWorkbookGate As Boolean, hasStructureLocks As Boolean
    hasColumnLocks = False
    hasWorkbookGate = False
    hasStructureLocks = False
    
    Dim tDef As Object
    For Each tDef In tbls
        Dim tName As String
        tName = tDef.Name
        If LCase(tName) = "columnlocks" Then hasColumnLocks = True
        If LCase(tName) = "workbookgate" Then hasWorkbookGate = True
        If LCase(tName) = "structurelocks" Then hasStructureLocks = True
    Next tDef
    
    db.Close
    
    If Not (hasColumnLocks And hasWorkbookGate And hasStructureLocks) Then
        res.Init False, "InvalidSchema", "Missing one or more required tables (ColumnLocks, WorkbookGate, StructureLocks)."
        Set ValidateSchema = res
        Exit Function
    End If
    
    res.Init True
    Set ValidateSchema = res
    Exit Function

ErrHandler:
    res.Init False, "SchemaValidationFailed", Err.Description
    Set ValidateSchema = res
End Function
