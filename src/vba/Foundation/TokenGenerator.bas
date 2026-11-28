Attribute VB_Name = "TokenGenerator"
Option Explicit

Private Type GUID_TYPE
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If VBA7 Then
    Private Declare PtrSafe Function CoCreateGuid Lib "ole32.dll" (ByRef pguid As GUID_TYPE) As Long
#Else
    Private Declare Function CoCreateGuid Lib "ole32.dll" (ByRef pguid As GUID_TYPE) As Long
#End If

' Generate a unique lowercase RFC-4122-formatted GUID token without using process ID.
Public Function GenerateToken() As String
    Dim g As GUID_TYPE
    Dim hr As Long
    hr = CoCreateGuid(g)
    If hr <> 0 Then
        Err.Raise vbObjectError + 513, "TokenGenerator.GenerateToken", "CoCreateGuid failed with HRESULT " & CStr(hr)
    End If

    GenerateToken = LCase$( _
        PadHex(g.Data1, 8) & "-" & _
        PadHex(g.Data2 And &HFFFF&, 4) & "-" & _
        PadHex(g.Data3 And &HFFFF&, 4) & "-" & _
        PadHex(g.Data4(0), 2) & PadHex(g.Data4(1), 2) & "-" & _
        PadHex(g.Data4(2), 2) & PadHex(g.Data4(3), 2) & _
        PadHex(g.Data4(4), 2) & PadHex(g.Data4(5), 2) & _
        PadHex(g.Data4(6), 2) & PadHex(g.Data4(7), 2))
End Function

Private Function PadHex(ByVal value As Long, ByVal width As Long) As String
    Dim h As String
    h = Hex$(value)
    If Len(h) < width Then
        PadHex = String$(width - Len(h), "0") & h
    Else
        PadHex = Right$(h, width)
    End If
End Function
