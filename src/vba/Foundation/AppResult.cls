VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "AppResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' 统一结果对象 (成功状态, 错误类别, 可确认原因, 附加负载)

Public IsSuccess As Boolean
Public ErrorCode As String
Public ErrorMessage As String
Public Payload As Variant

Public Sub Init(ByVal success As Boolean, Optional ByVal code As String = "", Optional ByVal msg As String = "", Optional ByVal data As Variant)
    IsSuccess = success
    ErrorCode = code
    ErrorMessage = msg
    If IsObject(data) Then
        Set Payload = data
    Else
        Payload = data
    End If
End Sub
