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

' Validates the fixed mddtlock.accdb schema (tables, columns, and primary/unique indexes).
' Never creates or upgrades tables/indexes.

Public Function ValidateOpenDatabase(ByVal db As Object) As AppResult
    Dim res As New AppResult
    If db Is Nothing Then
        res.Init False, "NullDatabase", "Database handle is Nothing.", , "AccessDeniedOrMissing"
        Set ValidateOpenDatabase = res
        Exit Function
    End If

    On Error GoTo SchemaErr

    Dim colCols As Variant
    colCols = Array("SheetName", "StudyName", "Username", "Token", "LeaseStartedAtUtc", "LeaseExpiresAtUtc", "BatchColumns")
    If Not ValidateTableAndIndexes(db, "ColumnLocks", colCols, Array("SheetName", "StudyName"), res) Then
        Set ValidateOpenDatabase = res
        Exit Function
    End If

    Dim gateCols As Variant
    gateCols = Array("GateKey", "Owner", "GateToken", "OperationKind", "Stage", "CreatedAtUtc")
    If Not ValidateTableAndIndexes(db, "WorkbookGate", gateCols, Array("GateKey"), res) Then
        Set ValidateOpenDatabase = res
        Exit Function
    End If

    Dim structCols As Variant
    structCols = Array("LockKey", "Username", "LeaseStartedAtUtc", "LeaseExpiresAtUtc")
    If Not ValidateTableAndIndexes(db, "StructureLocks", structCols, Array("LockKey"), res) Then
        Set ValidateOpenDatabase = res
        Exit Function
    End If

    res.Init True, "", "", True
    Set ValidateOpenDatabase = res
    Exit Function

SchemaErr:
    Dim msg As String
    msg = Err.Description
    Err.Clear
    res.Init False, "SchemaValidationFailed", "Access schema inspection failed: " & msg, , "AccessDeniedOrMissing"
    Set ValidateOpenDatabase = res
End Function

Private Function ValidateTableAndIndexes( _
    ByVal db As Object, _
    ByVal tableName As String, _
    ByVal requiredColumns As Variant, _
    ByVal requiredUniqueFields As Variant, _
    ByRef outRes As AppResult _
) As Boolean
    Dim tbl As Object
    Set tbl = FindTableDef(db, tableName)
    If tbl Is Nothing Then
        outRes.Init False, "SchemaMissingTable", "Required Access table '" & tableName & "' is missing.", , "AccessDeniedOrMissing"
        Exit Function
    End If

    Dim i As Long
    For i = LBound(requiredColumns) To UBound(requiredColumns)
        Dim colName As String
        colName = CStr(requiredColumns(i))
        If Not TableHasField(tbl, colName) Then
            outRes.Init False, "SchemaMissingColumn", "Table '" & tableName & "' is missing required column '" & colName & "'.", , "AccessDeniedOrMissing"
            Exit Function
        End If
    Next i

    If Not TableHasUniqueIndexCovering(tbl, requiredUniqueFields) Then
        outRes.Init False, "SchemaMissingIndex", "Table '" & tableName & "' is missing required unique/primary index.", , "AccessDeniedOrMissing"
        Exit Function
    End If

    ValidateTableAndIndexes = True
End Function

Private Function FindTableDef(ByVal db As Object, ByVal tableName As String) As Object
    Dim tDef As Object
    For Each tDef In db.TableDefs
        If StrComp(tDef.Name, tableName, vbTextCompare) = 0 Then
            Set FindTableDef = tDef
            Exit Function
        End If
    Next tDef
    Set FindTableDef = Nothing
End Function

Private Function TableHasField(ByVal tbl As Object, ByVal fieldName As String) As Boolean
    Dim fld As Object
    For Each fld In tbl.Fields
        If StrComp(fld.Name, fieldName, vbTextCompare) = 0 Then
            TableHasField = True
            Exit Function
        End If
    Next fld
End Function

Private Function TableHasUniqueIndexCovering(ByVal tbl As Object, ByVal requiredFields As Variant) As Boolean
    Dim expectedCount As Long
    expectedCount = UBound(requiredFields) - LBound(requiredFields) + 1

    Dim idx As Object
    For Each idx In tbl.Indexes
        If idx.Unique Or idx.Primary Then
            If idx.Fields.Count = expectedCount Then
                Dim allMatch As Boolean
                allMatch = True
                Dim i As Long
                For i = LBound(requiredFields) To UBound(requiredFields)
                    Dim idxField As Object
                    Set idxField = idx.Fields(i - LBound(requiredFields))
                    If StrComp(idxField.Name, CStr(requiredFields(i)), vbTextCompare) <> 0 Then
                        allMatch = False
                        Exit For
                    End If
                Next i
                If allMatch Then
                    TableHasUniqueIndexCovering = True
                    Exit Function
                End If
            End If
        End If
    Next idx
End Function
