VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ConfigService"
Option Explicit

' Service to parse and validate config.ini
Private mReader As ITextReader

Public Sub Initialize(ByVal reader As ITextReader)
    Set mReader = reader
End Sub

Public Function LoadConfig(ByVal filePath As String) As AppResult
    Dim res As AppResult
    Set res = mReader.ReadAll(filePath)
    
    If Not res.IsSuccess Then
        Set LoadConfig = res
        Exit Function
    End If
    
    ' Implementation of parsing logic
    Dim lines As Variant
    lines = Split(res.Payload, vbCrLf)
    
    Dim i As Long
    Dim versionFound As Boolean
    
    For i = LBound(lines) To UBound(lines)
        Dim line As String
        line = Trim(lines(i))
        
        If line = "" Then GoTo NextLine
        
        ' Check Version
        If LCase(Left(line, 8)) = "version=" Then
            If Mid(line, 9) <> "2" Then
                Dim errRes As New AppResult
                errRes.Init False, "InvalidVersion", "Version must be 2"
                Set LoadConfig = errRes
                Exit Function
            End If
            versionFound = True
        End If
        
NextLine:
    Next i
    
    If Not versionFound Then
        Dim errRes2 As New AppResult
        errRes2.Init False, "MissingVersion", "Version not found"
        Set LoadConfig = errRes2
        Exit Function
    End If
    
    Set LoadConfig = res ' Simplified
End Function
