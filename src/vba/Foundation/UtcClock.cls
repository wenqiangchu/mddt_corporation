VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UtcClock"
Option Explicit

' Wrapper for UTC time operations
Public Function GetUtcNow() As Date
    ' Simplified: assumes local time is UTC+8 for demonstration
    GetUtcNow = DateAdd("h", -8, Now)
End Function

' Simple time offset calculation, returns AppResult to handle overflow
Public Function AddMinutes(ByVal startTime As Date, ByVal minutes As Long) As AppResult
    Dim res As New AppResult
    On Error GoTo ErrHandler
    res.Init True, , , DateAdd("n", minutes, startTime)
    Set AddMinutes = res
    Exit Function
ErrHandler:
    Dim errRes As New AppResult
    errRes.Init False, "Overflow", "Time addition failed"
    Set AddMinutes = errRes
End Function
