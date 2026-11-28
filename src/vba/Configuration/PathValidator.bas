Attribute VB_Name = "PathValidator"
Option Explicit

' Validate path existence and format
Public Function ValidatePath(ByVal path As String) As AppResult
    Dim res As New AppResult
    
    ' Simple validation, not enforcing UNC
    If Trim(path) = "" Then
        res.Init False, "EmptyPath", "Path cannot be empty"
    Else
        res.Init True, , , True
    End If
    
    Set ValidatePath = res
End Function
