Attribute VB_Name = "TestRunner"
Option Explicit

' Simple Test Runner
Public Sub RunAllTests()
    Dim passed As Long
    Dim failed As Long
    
    ' TODO: Add test calls
    ' TestConfigReader
    ' TestUtcClock
    
    Debug.Print "Tests Completed: " & (passed + failed)
    Debug.Print "Passed: " & passed
    Debug.Print "Failed: " & failed
End Sub
