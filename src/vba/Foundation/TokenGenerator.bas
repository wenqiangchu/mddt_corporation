Attribute VB_Name = "TokenGenerator"
Option Explicit

' Generate unique token for locks/gates
Public Function GenerateToken() As String
    ' Simple implementation using GUID style, not relying on PID
    GenerateToken = Left$(CreateObject("Scriptlet.TypeLib").GUID, 38)
End Function
