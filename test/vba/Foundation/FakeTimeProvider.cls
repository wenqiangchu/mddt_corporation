VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FakeTimeProvider"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ITimeProvider

Public FixedUtcNow As Date

Public Sub SetUtcNowIso(ByVal isoUtc As String)
    Dim res As AppResult
    Set res = UtcClock.ParseIsoUtc(isoUtc)
    If Not res.IsSuccess Then
        Err.Raise vbObjectError + 601, "FakeTimeProvider", res.ErrorMessage
    End If
    FixedUtcNow = CDate(res.Payload)
End Sub

Private Function ITimeProvider_GetUtcNow() As Date
    ITimeProvider_GetUtcNow = FixedUtcNow
End Function
