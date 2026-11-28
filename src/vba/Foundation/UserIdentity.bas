Attribute VB_Name = "UserIdentity"
Option Explicit

' Get current Windows Username (without Domain)
Public Function GetWindowsUsername() As String
    Dim envUser As String
    envUser = Environ("USERNAME")
    If envUser = "" Then
        GetWindowsUsername = "unknown"
    Else
        GetWindowsUsername = LCase(envUser)
    End If
End Function

' Case-insensitive comparison
Public Function IsSameUser(ByVal user1 As String, ByVal user2 As String) As Boolean
    IsSameUser = (LCase(user1) = LCase(user2))
End Function
