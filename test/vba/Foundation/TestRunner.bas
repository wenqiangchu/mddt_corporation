Attribute VB_Name = "TestRunner"
Option Explicit

Public Function RunAllTests(Optional ByVal reportPath As String = vbNullString) As String
    TestAssert.ResetSuite
    Phase01Tests.RunPhase01Tests
    RunAllTests = TestAssert.FinalizeAndWriteReport(reportPath)
End Function

Public Function RunPhase01Only(Optional ByVal reportPath As String = vbNullString) As String
    TestAssert.ResetSuite
    Phase01Tests.RunPhase01Tests
    RunPhase01Only = TestAssert.FinalizeAndWriteReport(reportPath)
End Function
