Attribute VB_Name = "TestAssert"
Option Explicit

Private mTotalCases As Long
Private mPassedCases As Long
Private mFailedCases As Long
Private mCurrentCaseId As String
Private mCurrentCaseFailed As Boolean
Private mReportLines As Collection
Private mTracePath As String

Public Sub SetTracePath(ByVal path As String)
    mTracePath = path
End Sub

Public Sub ResetSuite()
    mTotalCases = 0
    mPassedCases = 0
    mFailedCases = 0
    mCurrentCaseId = ""
    mCurrentCaseFailed = False
    Set mReportLines = New Collection
End Sub

Public Sub BeginCase(ByVal caseId As String, ByVal description As String)
    FinalizeOpenCase
    mCurrentCaseId = caseId
    mCurrentCaseFailed = False
    mTotalCases = mTotalCases + 1
    mReportLines.Add "[CASE] " & caseId & " - " & description
    If Len(mTracePath) > 0 Then
        Dim fn As Integer
        fn = FreeFile
        Open mTracePath For Append As #fn
        Print #fn, "BEGIN " & caseId
        Close #fn
    End If
End Sub

Public Sub EndCase()
    FinalizeOpenCase
End Sub

Private Sub FinalizeOpenCase()
    If Len(mCurrentCaseId) = 0 Then Exit Sub
    If mCurrentCaseFailed Then
        mFailedCases = mFailedCases + 1
        mReportLines.Add "  => [FAIL] " & mCurrentCaseId
    Else
        mPassedCases = mPassedCases + 1
        mReportLines.Add "  => [PASS] " & mCurrentCaseId
    End If
    mCurrentCaseId = ""
    mCurrentCaseFailed = False
End Sub

Public Sub AssertTrue(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then
        mCurrentCaseFailed = True
        mReportLines.Add "  [ASSERT FAIL] " & message
    End If
End Sub

Public Sub AssertFalse(ByVal condition As Boolean, ByVal message As String)
    AssertTrue (Not condition), message
End Sub

Public Sub AssertEqualString(ByVal expected As String, ByVal actual As String, ByVal message As String)
    If StrComp(expected, actual, vbBinaryCompare) <> 0 Then
        mCurrentCaseFailed = True
        mReportLines.Add "  [ASSERT FAIL] " & message & " | Expected='" & expected & "' Actual='" & actual & "'"
    End If
End Sub

Public Sub AssertEqualLong(ByVal expected As Long, ByVal actual As Long, ByVal message As String)
    If expected <> actual Then
        mCurrentCaseFailed = True
        mReportLines.Add "  [ASSERT FAIL] " & message & " | Expected=" & CStr(expected) & " Actual=" & CStr(actual)
    End If
End Sub

Public Sub FailUnexpectedError(ByVal context As String)
    mCurrentCaseFailed = True
    mReportLines.Add "  [UNEXPECTED ERR] " & context & " | Err#" & CStr(Err.Number) & ": " & Err.Description
End Sub

Public Function FinalizeAndWriteReport(ByVal reportPath As String) As String
    FinalizeOpenCase

    Dim summary As String
    summary = "TOTAL=" & CStr(mTotalCases) & " PASSED=" & CStr(mPassedCases) & " FAILED=" & CStr(mFailedCases)
    mReportLines.Add summary

    If Len(Trim$(reportPath)) > 0 Then
        Dim stm As Object
        Set stm = CreateObject("ADODB.Stream")
        stm.Type = 2 ' adTypeText
        stm.Charset = "utf-8"
        stm.Open
        Dim item As Variant
        For Each item In mReportLines
            stm.WriteText CStr(item) & vbCrLf
        Next item
        stm.SaveToFile reportPath, 2 ' adSaveCreateOverWrite
        stm.Close
    End If

    FinalizeAndWriteReport = summary
End Function
