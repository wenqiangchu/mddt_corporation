Attribute VB_Name = "UtcClock"
Option Explicit

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

#If VBA7 Then
    Private Declare PtrSafe Sub GetSystemTime Lib "kernel32" (ByRef lpSystemTime As SYSTEMTIME)
#Else
    Private Declare Sub GetSystemTime Lib "kernel32" (ByRef lpSystemTime As SYSTEMTIME)
#End If

Private Const MAX_SAFE_YEAR As Long = 9999
Private Const EFFECTIVE_GRACE_MINUTES As Long = 5

Public Function GetSystemUtcNow(Optional ByVal provider As ITimeProvider = Nothing) As Date
    If Not provider Is Nothing Then
        GetSystemUtcNow = provider.GetUtcNow()
        Exit Function
    End If

    Dim st As SYSTEMTIME
    GetSystemTime st
    GetSystemUtcNow = DateSerial(st.wYear, st.wMonth, st.wDay) + TimeSerial(st.wHour, st.wMinute, st.wSecond)
End Function

Public Function FormatIsoUtc(ByVal utcValue As Date) As String
    FormatIsoUtc = Format$(Year(utcValue), "0000") & "-" & _
                   Format$(Month(utcValue), "00") & "-" & _
                   Format$(Day(utcValue), "00") & "T" & _
                   Format$(Hour(utcValue), "00") & ":" & _
                   Format$(Minute(utcValue), "00") & ":" & _
                   Format$(Second(utcValue), "00") & "Z"
End Function

Public Function ParseIsoUtc(ByVal isoText As String) As AppResult
    Dim res As New AppResult
    Dim s As String
    s = Trim$(isoText)

    ' Expected strict format: YYYY-MM-DDTHH:MM:SSZ (length 20)
    If Len(s) <> 20 Then
        res.Init False, "InvalidIsoUtc", "Invalid UTC timestamp length: '" & isoText & "'.", , "ValidationError"
        Set ParseIsoUtc = res
        Exit Function
    End If

    If Mid$(s, 5, 1) <> "-" Or Mid$(s, 8, 1) <> "-" Or _
       UCase$(Mid$(s, 11, 1)) <> "T" Or Mid$(s, 14, 1) <> ":" Or _
       Mid$(s, 17, 1) <> ":" Or UCase$(Right$(s, 1)) <> "Z" Then
        res.Init False, "InvalidIsoUtc", "Invalid UTC timestamp format: '" & isoText & "'.", , "ValidationError"
        Set ParseIsoUtc = res
        Exit Function
    End If

    Dim yr As Long, mo As Long, dy As Long, hr As Long, mn As Long, sc As Long
    If Not TryParseDigits(Mid$(s, 1, 4), yr) Or _
       Not TryParseDigits(Mid$(s, 6, 2), mo) Or _
       Not TryParseDigits(Mid$(s, 9, 2), dy) Or _
       Not TryParseDigits(Mid$(s, 12, 2), hr) Or _
       Not TryParseDigits(Mid$(s, 15, 2), mn) Or _
       Not TryParseDigits(Mid$(s, 18, 2), sc) Then
        res.Init False, "InvalidIsoUtc", "Non-numeric component in UTC timestamp: '" & isoText & "'.", , "ValidationError"
        Set ParseIsoUtc = res
        Exit Function
    End If

    If yr < 1900 Or yr > MAX_SAFE_YEAR Or mo < 1 Or mo > 12 Or dy < 1 Or dy > 31 Or _
       hr < 0 Or hr > 23 Or mn < 0 Or mn > 59 Or sc < 0 Or sc > 59 Then
        res.Init False, "InvalidIsoUtc", "Out-of-range component in UTC timestamp: '" & isoText & "'.", , "ValidationError"
        Set ParseIsoUtc = res
        Exit Function
    End If

    Dim dt As Date
    dt = DateSerial(yr, mo, dy)
    ' Detect DateSerial calendar rollover (e.g. Feb 30 -> Mar 2)
    If Year(dt) <> yr Or Month(dt) <> mo Or Day(dt) <> dy Then
        res.Init False, "InvalidIsoUtc", "Invalid calendar date in UTC timestamp: '" & isoText & "'.", , "ValidationError"
        Set ParseIsoUtc = res
        Exit Function
    End If

    dt = dt + TimeSerial(hr, mn, sc)
    res.Init True, "", "", dt
    Set ParseIsoUtc = res
End Function

Public Function AddMinutesSafe(ByVal startTime As Date, ByVal minutesToAdd As Double) As AppResult
    Dim res As New AppResult
    On Error GoTo OverflowHandler

    If minutesToAdd < -52560000# Or minutesToAdd > 52560000# Then
        res.Init False, "UtcOverflow", "Duration causes UTC expiration date overflow.", , "ValidationError"
        Set AddMinutesSafe = res
        Exit Function
    End If

    Dim deltaDays As Double
    deltaDays = minutesToAdd / 1440#

    Dim maxDate As Double
    maxDate = CDbl(DateSerial(MAX_SAFE_YEAR, 12, 31) + TimeSerial(23, 59, 59))
    Dim minDate As Double
    minDate = CDbl(DateSerial(1900, 1, 1))

    Dim rawTarget As Double
    rawTarget = CDbl(startTime) + deltaDays
    If rawTarget > maxDate Or rawTarget < minDate Then
        res.Init False, "UtcOverflow", "Calculated UTC timestamp exceeds representable range.", , "ValidationError"
        Set AddMinutesSafe = res
        Exit Function
    End If

    Dim resultDate As Date
    resultDate = CDate(rawTarget)
    res.Init True, "", "", resultDate
    Set AddMinutesSafe = res
    Exit Function

OverflowHandler:
    Err.Clear
    res.Init False, "UtcOverflow", "Arithmetic overflow while computing UTC expiration timestamp.", , "ValidationError"
    Set AddMinutesSafe = res
End Function

' Unified rule (Q-13 / R-01): EffectiveExpiryAt = LeaseExpiresAtUtc + 5 minutes.
Public Function ComputeEffectiveExpiryUtc(ByVal leaseExpiresAtUtc As Date) As AppResult
    Set ComputeEffectiveExpiryUtc = AddMinutesSafe(leaseExpiresAtUtc, EFFECTIVE_GRACE_MINUTES)
End Function

Public Function IsColumnLeaseActive(ByVal nowUtc As Date, ByVal leaseExpiresAtUtc As Date) As AppResult
    Dim effRes As AppResult
    Set effRes = ComputeEffectiveExpiryUtc(leaseExpiresAtUtc)
    If Not effRes.IsSuccess Then
        Set IsColumnLeaseActive = effRes
        Exit Function
    End If

    Dim effDate As Date
    effDate = CDate(effRes.Payload)

    Dim res As New AppResult
    ' Active iff nowUtc < EffectiveExpiryAt (comparing down to whole seconds)
    Dim diffSeconds As Long
    diffSeconds = DateDiff("s", nowUtc, effDate)
    res.Init True, "", "", (diffSeconds > 0)
    Set IsColumnLeaseActive = res
End Function

Private Function TryParseDigits(ByVal s As String, ByRef outVal As Long) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        Dim ch As Integer
        ch = AscW(Mid$(s, i, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next i
    outVal = CLng(s)
    TryParseDigits = True
End Function
