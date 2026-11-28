Attribute VB_Name = "UserIdentity"
Option Explicit

' Extract pure Windows login username without Domain prefix; reject blank identity.
Public Function ResolveWindowsUsername(Optional ByVal overrideRaw As String = vbNullString, Optional ByVal useOverride As Boolean = False) As AppResult
    Dim res As New AppResult
    Dim raw As String
    If useOverride Then
        raw = overrideRaw
    Else
        raw = Environ$("USERNAME")
    End If

    raw = Trim$(raw)
    Dim slashPos As Long
    slashPos = InStrRev(raw, "\")
    If slashPos > 0 Then
        raw = Trim$(Mid$(raw, slashPos + 1))
    End If

    If Len(raw) = 0 Then
        res.Init False, "EmptyUsername", "Current Windows username could not be resolved.", , "AccessDeniedOrMissing"
        Set ResolveWindowsUsername = res
        Exit Function
    End If

    res.Init True, "", "", raw
    Set ResolveWindowsUsername = res
End Function

Public Function GetWindowsUsername() As String
    Dim res As AppResult
    Set res = ResolveWindowsUsername()
    If res.IsSuccess Then
        GetWindowsUsername = CStr(res.Payload)
    Else
        GetWindowsUsername = ""
    End If
End Function

Public Function IsSameUser(ByVal user1 As String, ByVal user2 As String) As Boolean
    Dim u1 As String
    Dim u2 As String
    u1 = NormalizeUserToken(user1)
    u2 = NormalizeUserToken(user2)
    If Len(u1) = 0 Or Len(u2) = 0 Then
        IsSameUser = False
        Exit Function
    End If
    IsSameUser = (StrComp(u1, u2, vbTextCompare) = 0)
End Function

Private Function NormalizeUserToken(ByVal raw As String) As String
    Dim s As String
    s = Trim$(raw)
    Dim pos As Long
    pos = InStrRev(s, "\")
    If pos > 0 Then s = Trim$(Mid$(s, pos + 1))
    NormalizeUserToken = s
End Function
