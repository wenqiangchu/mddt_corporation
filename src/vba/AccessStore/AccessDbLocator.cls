VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AccessDbLocator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Derive per-MDDT Access database path without requiring workbook open or creating files:
' <workbook_directory>\history\mddtlock\<workbook_file_name>\mddtlock.accdb
Public Function ResolveDbPath(ByVal workbookFullPath As String) As AppResult
    Dim res As New AppResult
    Dim syntaxRes As AppResult
    Set syntaxRes = PathValidator.ValidateWorkbookPathSyntax(workbookFullPath)
    If Not syntaxRes.IsSuccess Then
        Set ResolveDbPath = syntaxRes
        Exit Function
    End If

    Dim cleanPath As String
    cleanPath = CStr(syntaxRes.Payload)
    Dim parentDir As String
    Dim fileName As String
    parentDir = PathValidator.ExtractParentDirectory(cleanPath)
    fileName = PathValidator.ExtractFileNameFromPath(cleanPath)

    If Len(parentDir) = 0 Or Len(fileName) = 0 Then
        res.Init False, "InvalidWorkbookPath", "Cannot derive Access database directory from '" & cleanPath & "'.", , "ValidationError"
        Set ResolveDbPath = res
        Exit Function
    End If

    If Right$(parentDir, 1) = "\" Then
        parentDir = Left$(parentDir, Len(parentDir) - 1)
    End If

    Dim dbPath As String
    dbPath = parentDir & "\history\mddtlock\" & fileName & "\mddtlock.accdb"
    res.Init True, "", "", dbPath
    Set ResolveDbPath = res
End Function

' Derive path and verify target database file exists and is not a directory.
Public Function GetExistingAccessDbPath(ByVal workbookFullPath As String, Optional ByVal probe As IFileSystemProbe = Nothing) As AppResult
    Dim pathRes As AppResult
    Set pathRes = ResolveDbPath(workbookFullPath)
    If Not pathRes.IsSuccess Then
        Set GetExistingAccessDbPath = pathRes
        Exit Function
    End If

    Dim dbPath As String
    dbPath = CStr(pathRes.Payload)

    Dim activeProbe As IFileSystemProbe
    If probe Is Nothing Then
        Set activeProbe = New WindowsFileSystemProbe
    Else
        Set activeProbe = probe
    End If

    Dim inspectRes As AppResult
    Set inspectRes = activeProbe.InspectTargetPath(dbPath)
    If Not inspectRes.IsSuccess Then
        Set GetExistingAccessDbPath = inspectRes
        Exit Function
    End If

    Dim res As New AppResult
    Select Case CStr(inspectRes.Payload)
        Case "File"
            res.Init True, "", "", dbPath
        Case "Directory"
            res.Init False, "DbPathIsDirectory", "Expected Access database file but found directory: '" & dbPath & "'.", , "AccessDeniedOrMissing"
        Case "Missing"
            res.Init False, "DbMissing", "Access database does not exist (tool never auto-creates databases): '" & dbPath & "'.", , "AccessDeniedOrMissing"
        Case Else
            res.Init False, "DbStateUnknown", "Cannot determine Access database state for '" & dbPath & "'.", , "UnknownOutcome"
    End Select
    Set GetExistingAccessDbPath = res
End Function
