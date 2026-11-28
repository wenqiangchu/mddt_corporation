VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WorkbookContext"
Option Explicit

' Bind to current Tool Workbook instance
Private mWorkbook As Workbook

Public Property Set WorkbookInstance(ByVal wb As Workbook)
    Set mWorkbook = wb
End Property

Public Property Get WorkbookInstance() As Workbook
    Set WorkbookInstance = mWorkbook
End Property

' Initialize context on Workbook Open
Public Sub InitializeContext(ByVal wb As Workbook)
    Set mWorkbook = wb
    ' Disable AutoRecover for this specific workbook only
    mWorkbook.EnableAutoRecover = False
End Sub
