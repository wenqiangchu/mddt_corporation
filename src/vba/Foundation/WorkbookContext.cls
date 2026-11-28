VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WorkbookContext"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Bind explicitly to the owning Tool Workbook; never derive state from ActiveWorkbook/ActiveSheet
' or write session state to Application.StatusBar.

Private mWorkbook As Workbook
Private mBaseSheet As Worksheet
Private mLocalSheet As Worksheet

Public Property Get WorkbookInstance() As Workbook
    Set WorkbookInstance = mWorkbook
End Property

Public Property Get BaseSheet() As Worksheet
    Set BaseSheet = mBaseSheet
End Property

Public Property Get LocalSheet() As Worksheet
    Set LocalSheet = mLocalSheet
End Property

Public Function InitializeContext(ByVal wb As Workbook) As AppResult
    Dim res As New AppResult
    If wb Is Nothing Then
        res.Init False, "NullWorkbook", "Tool Workbook reference cannot be Nothing.", , "ValidationError"
        Set InitializeContext = res
        Exit Function
    End If

    On Error GoTo HostErr
    Set mWorkbook = wb
    ' Disable AutoRecover on this Tool Workbook only; never touch Application.AutoRecover.Enabled.
    mWorkbook.EnableAutoRecover = False

    Set mBaseSheet = FindWorksheetByName(wb, "Base")
    Set mLocalSheet = FindWorksheetByName(wb, "Local")

    If mBaseSheet Is Nothing Or mLocalSheet Is Nothing Then
        res.Init False, "MissingWorkspaceSheets", "Tool Workbook must contain fixed 'Base' and 'Local' worksheets.", , "ValidationError"
        Set InitializeContext = res
        Exit Function
    End If

    res.Init True
    Set InitializeContext = res
    Exit Function

HostErr:
    Dim errMsg As String
    errMsg = Err.Description
    Err.Clear
    res.Init False, "ContextInitError", "Failed to initialize Tool Workbook context: " & errMsg, , "UnknownOutcome"
    Set InitializeContext = res
End Function

Private Function FindWorksheetByName(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, sheetName, vbBinaryCompare) = 0 Then
            Set FindWorksheetByName = ws
            Exit Function
        End If
    Next ws
    Set FindWorksheetByName = Nothing
End Function
