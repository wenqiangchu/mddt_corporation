VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeFileSystemProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IFileSystemProbe

Private mStates As Collection

Private Sub Class_Initialize()
    Set mStates = New Collection
End Sub

Public Sub SetPathState(ByVal pathKey As String, ByVal stateKind As String, Optional ByVal failCode As String = "", Optional ByVal failMsg As String = "")
    ' Store pipe-separated entry: pathKey|stateKind|failCode|failMsg
    mStates.Add Array(pathKey, stateKind, failCode, failMsg)
End Sub

Private Function IFileSystemProbe_InspectTargetPath(ByVal targetPath As String) As AppResult
    Dim res As New AppResult
    Dim i As Long
    For i = mStates.Count To 1 Step -1
        Dim entry As Variant
        entry = mStates(i)
        If StrComp(CStr(entry(0)), targetPath, vbBinaryCompare) = 0 Then
            If Len(CStr(entry(2))) > 0 Then
                res.Init False, CStr(entry(2)), CStr(entry(3)), , "AccessDeniedOrMissing"
            Else
                res.Init True, "", "", CStr(entry(1))
            End If
            Set IFileSystemProbe_InspectTargetPath = res
            Exit Function
        End If
    Next i

    res.Init True, "", "", "File"
    Set IFileSystemProbe_InspectTargetPath = res
End Function
