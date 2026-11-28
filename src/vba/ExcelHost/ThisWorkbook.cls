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

Private mContext As WorkbookContext

Public Property Get ToolContext() As Object
    If mContext Is Nothing Then
        Set mContext = New WorkbookContext
        mContext.InitializeContext Me
    End If
    Set ToolContext = mContext
End Property

Friend Property Get TypedToolContext() As WorkbookContext
    If mContext Is Nothing Then
        Set mContext = New WorkbookContext
        mContext.InitializeContext Me
    End If
    Set TypedToolContext = mContext
End Property

Private Sub Workbook_Open()
    Set mContext = New WorkbookContext
    mContext.InitializeContext Me
End Sub
