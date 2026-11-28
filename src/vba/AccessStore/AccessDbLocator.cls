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

' Locate Access database path for a given workbook:
' <workbook_directory>\history\mddtlock\<workbook_file_name>\mddtlock.accdb
Public Function GetAccessDbPath(ByVal workbookFullPath As String) As AppResult
    Dim res As New AppResult
    If workbookFullPath = "" Then
        res.Init False, "InvalidPath", "Workbook full path is empty."
        Set GetAccessDbPath = res
        Exit Function
    End If
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FileExists(workbookFullPath) Then
        res.Init False, "FileNotFound", "Target workbook file does not exist: " & workbookFullPath
        Set GetAccessDbPath = res
        Exit Function
    End If
    
    Dim parentDir As String
    parentDir = fso.GetParentFolderName(workbookFullPath)
    Dim wbName As String
    wbName = fso.GetFileName(workbookFullPath)
    
    Dim accdbPath As String
    accdbPath = fso.BuildPath(parentDir, "history")
    accdbPath = fso.BuildPath(accdbPath, "mddtlock")
    accdbPath = fso.BuildPath(accdbPath, wbName)
    accdbPath = fso.BuildPath(accdbPath, "mddtlock.accdb")
    
    res.Init True, , , accdbPath
    Set GetAccessDbPath = res
End Function
