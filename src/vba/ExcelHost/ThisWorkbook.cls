VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior = 0  'vbNone
  MTSTransactionMode = 0  'NotAnMTSObject
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

' Workbook instance context
Private mContext As WorkbookContext

Private Sub Workbook_Open()
    ' Initialize context and disable AutoRecover for this workbook only
    Set mContext = New WorkbookContext
    mContext.InitializeContext Me
End Sub
