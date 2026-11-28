VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WindowsFileSystemProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IFileSystemProbe

Public Function InspectTargetPath(ByVal targetPath As String) As AppResult
    Dim res As New AppResult
    On Error GoTo ProbeErr

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    If fso.FolderExists(targetPath) Then
        res.Init True, "", "", "Directory"
        Set InspectTargetPath = res
        Exit Function
    End If

    If fso.FileExists(targetPath) Then
        ' Verify read access metadata is queryable
        Dim f As Object
        Set f = fso.GetFile(targetPath)
        Dim dummySize As Variant
        dummySize = f.Size
        res.Init True, "", "", "File"
        Set InspectTargetPath = res
        Exit Function
    End If

    res.Init True, "", "", "Missing"
    Set InspectTargetPath = res
    Exit Function

ProbeErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    Err.Clear

    If errNum = 70 Then
        res.Init False, "AccessDenied", "Permission denied while inspecting '" & targetPath & "'.", , "AccessDeniedOrMissing"
    Else
        res.Init False, "PathUnreachable", "Cannot access path '" & targetPath & "': " & errDesc, , "AccessDeniedOrMissing"
    End If
    Set InspectTargetPath = res
End Function

Private Function IFileSystemProbe_InspectTargetPath(ByVal targetPath As String) As AppResult
    Set IFileSystemProbe_InspectTargetPath = InspectTargetPath(targetPath)
End Function
