VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeTextReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ITextReader

Public ConfiguredSuccess As Boolean
Public ConfiguredText As String
Public ConfiguredErrorCode As String
Public ConfiguredErrorMessage As String
Public ConfiguredErrorCategory As String
Public LastRequestedPath As String

Public Sub ConfigureText(ByVal textContent As String)
    ConfiguredSuccess = True
    ConfiguredText = textContent
    ConfiguredErrorCode = ""
    ConfiguredErrorMessage = ""
    ConfiguredErrorCategory = ""
End Sub

Public Sub ConfigureFailure(ByVal code As String, ByVal message As String, Optional ByVal category As String = "AccessDeniedOrMissing")
    ConfiguredSuccess = False
    ConfiguredText = ""
    ConfiguredErrorCode = code
    ConfiguredErrorMessage = message
    ConfiguredErrorCategory = category
End Sub

Private Function ITextReader_ReadAllText(ByVal filePath As String) As AppResult
    LastRequestedPath = filePath
    Dim res As New AppResult
    If ConfiguredSuccess Then
        res.Init True, "", "", ConfiguredText
    Else
        res.Init False, ConfiguredErrorCode, ConfiguredErrorMessage, , ConfiguredErrorCategory
    End If
    Set ITextReader_ReadAllText = res
End Function
