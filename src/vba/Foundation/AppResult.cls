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

' Unified result carrier across configuration, DAO coordination, and workbook workflows.
' ErrorCategory values: "", "ValidationError", "AccessDeniedOrMissing", "ConflictOrBusy", "UnknownOutcome", "RecoveryRequired"

Public IsSuccess As Boolean
Public ErrorCategory As String
Public ErrorCode As String
Public ErrorMessage As String
Public Payload As Variant

Public Sub Init( _
    ByVal success As Boolean, _
    Optional ByVal code As String = "", _
    Optional ByVal msg As String = "", _
    Optional ByVal data As Variant, _
    Optional ByVal category As String = "" _
)
    IsSuccess = success
    ErrorCode = code
    ErrorMessage = msg
    If Not success And Len(category) = 0 Then
        ErrorCategory = "ValidationError"
    Else
        ErrorCategory = category
    End If

    If Not IsMissing(data) Then
        If IsObject(data) Then
            Set Payload = data
        Else
            Payload = data
        End If
    End If
End Sub

Public Function CloneFailure() As AppResult
    Dim copy As New AppResult
    copy.Init False, ErrorCode, ErrorMessage, Payload, ErrorCategory
    Set CloneFailure = copy
End Function
