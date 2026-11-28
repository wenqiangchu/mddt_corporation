Attribute VB_Name = "PathValidator"
Option Explicit

' Trim ASCII spaces (0x20) and horizontal tabs (0x09) from both ends of a string.
Public Function TrimSpaceAndTab(ByVal raw As String) As String
    Dim startIdx As Long
    Dim endIdx As Long
    Dim lengthVal As Long
    lengthVal = Len(raw)
    If lengthVal = 0 Then
        TrimSpaceAndTab = ""
        Exit Function
    End If

    startIdx = 1
    Do While startIdx <= lengthVal
        Dim cStart As Integer
        cStart = AscW(Mid$(raw, startIdx, 1))
        If cStart <> 32 And cStart <> 9 Then Exit Do
        startIdx = startIdx + 1
    Loop

    If startIdx > lengthVal Then
        TrimSpaceAndTab = ""
        Exit Function
    End If

    endIdx = lengthVal
    Do While endIdx >= startIdx
        Dim cEnd As Integer
        cEnd = AscW(Mid$(raw, endIdx, 1))
        If cEnd <> 32 And cEnd <> 9 Then Exit Do
        endIdx = endIdx - 1
    Loop

    TrimSpaceAndTab = Mid$(raw, startIdx, endIdx - startIdx + 1)
End Function

' Validate configured workbook path syntax without enforcing UNC over drive-letter paths.
' Accepts absolute UNC (\\server\share\file.xlsx) and absolute drive paths (C:\dir\file.xlsx).
' Rejects empty, relative, drive-relative (C:foo.xlsx), root-only, or illegal Windows filename characters.
Public Function ValidateWorkbookPathSyntax(ByVal rawPath As String) As AppResult
    Dim res As New AppResult
    Dim p As String
    p = TrimSpaceAndTab(rawPath)

    If Len(p) = 0 Then
        res.Init False, "EmptyWorkbookPath", "WorkbookPath value cannot be empty.", , "ValidationError"
        Set ValidateWorkbookPathSyntax = res
        Exit Function
    End If

    If HasIllegalPathCharacters(p) Then
        res.Init False, "InvalidPathCharacters", "WorkbookPath contains illegal characters: '" & p & "'.", , "ValidationError"
        Set ValidateWorkbookPathSyntax = res
        Exit Function
    End If

    If InStr(1, p, "/", vbBinaryCompare) > 0 Then
        res.Init False, "RelativeOrNonWindowsPath", "WorkbookPath must use Windows backslashes and be an absolute path: '" & p & "'.", , "ValidationError"
        Set ValidateWorkbookPathSyntax = res
        Exit Function
    End If

    Dim isUnc As Boolean
    Dim isDriveAbs As Boolean

    If Left$(p, 2) = "\\" Then
        ' UNC path: \\server\share\subpath
        If Left$(p, 4) = "\\?\" Or Left$(p, 4) = "\\.\" Then
            res.Init False, "UnsupportedDevicePath", "Device namespace paths are not supported: '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If

        Dim restUnc As String
        restUnc = Mid$(p, 3)
        Dim parts() As String
        parts = Split(restUnc, "\")
        ' Need at least server, share, and filename (3 non-empty segments, no '.' or '..' traversal)
        If UBound(parts) < 2 Then
            res.Init False, "IncompleteUncPath", "UNC WorkbookPath must include server, share, and workbook filename: '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If
        If Len(parts(0)) = 0 Or Len(parts(1)) = 0 Or Len(parts(UBound(parts))) = 0 Then
            res.Init False, "MalformedUncPath", "UNC WorkbookPath contains empty server, share, or filename segment: '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If
        If HasDotSegments(parts, 2) Then
            res.Init False, "RelativeSegmentInPath", "WorkbookPath cannot contain relative '.' or '..' segments: '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If
        isUnc = True
    ElseIf Len(p) >= 3 And IsAsciiLetter(Left$(p, 1)) And Mid$(p, 2, 2) = ":\" Then
        Dim driveParts() As String
        driveParts = Split(Mid$(p, 4), "\")
        If UBound(driveParts) < 0 Then
            res.Init False, "RootDirectoryPath", "WorkbookPath cannot point to a drive root directory: '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If
        If Len(driveParts(UBound(driveParts))) = 0 Then
            res.Init False, "DirectoryTrailingSlash", "WorkbookPath cannot end with a trailing backslash (directory): '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If
        If HasDotSegments(driveParts, 0) Then
            res.Init False, "RelativeSegmentInPath", "WorkbookPath cannot contain relative '.' or '..' segments: '" & p & "'.", , "ValidationError"
            Set ValidateWorkbookPathSyntax = res
            Exit Function
        End If
        isDriveAbs = True
    Else
        res.Init False, "RelativePathRejected", "WorkbookPath must be an absolute path (relative paths are not supported): '" & p & "'.", , "ValidationError"
        Set ValidateWorkbookPathSyntax = res
        Exit Function
    End If

    If Not isUnc And Not isDriveAbs Then
        res.Init False, "InvalidWorkbookPath", "Invalid WorkbookPath: '" & p & "'.", , "ValidationError"
        Set ValidateWorkbookPathSyntax = res
        Exit Function
    End If

    res.Init True, "", "", p
    Set ValidateWorkbookPathSyntax = res
End Function

' Inspect physical target if a probe is supplied: reject directories, missing files, or unreachable targets.
Public Function ValidateWorkbookTargetReachable(ByVal validatedPath As String, ByVal probe As IFileSystemProbe) As AppResult
    Dim res As New AppResult
    If probe Is Nothing Then
        res.Init True, "", "", validatedPath
        Set ValidateWorkbookTargetReachable = res
        Exit Function
    End If

    Dim probeRes As AppResult
    Set probeRes = probe.InspectTargetPath(validatedPath)
    If Not probeRes.IsSuccess Then
        Set ValidateWorkbookTargetReachable = probeRes
        Exit Function
    End If

    Select Case CStr(probeRes.Payload)
        Case "Directory"
            res.Init False, "PathIsDirectory", "WorkbookPath points to a directory instead of a workbook file: '" & validatedPath & "'.", , "ValidationError"
        Case "Missing"
            res.Init False, "TargetFileMissing", "Configured MDDT workbook does not exist: '" & validatedPath & "'.", , "AccessDeniedOrMissing"
        Case "File"
            res.Init True, "", "", validatedPath
        Case Else
            res.Init False, "UnknownTargetState", "Unexpected target inspection state for '" & validatedPath & "'.", , "UnknownOutcome"
    End Select

    Set ValidateWorkbookTargetReachable = res
End Function

Public Function ExtractFileNameFromPath(ByVal fullPath As String) As String
    Dim pos As Long
    pos = InStrRev(fullPath, "\")
    If pos > 0 Then
        ExtractFileNameFromPath = Mid$(fullPath, pos + 1)
    Else
        ExtractFileNameFromPath = fullPath
    End If
End Function

Public Function ExtractParentDirectory(ByVal fullPath As String) As String
    Dim pos As Long
    pos = InStrRev(fullPath, "\")
    If pos > 1 Then
        ExtractParentDirectory = Left$(fullPath, pos - 1)
    Else
        ExtractParentDirectory = ""
    End If
End Function

Private Function IsAsciiLetter(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    Dim code As Integer
    code = AscW(ch)
    IsAsciiLetter = ((code >= 65 And code <= 90) Or (code >= 97 And code <= 122))
End Function

Private Function HasIllegalPathCharacters(ByVal p As String) As Boolean
    Dim i As Long
    For i = 1 To Len(p)
        Dim ch As String
        ch = Mid$(p, i, 1)
        Dim code As Integer
        code = AscW(ch)
        If code >= 0 And code < 32 Then
            HasIllegalPathCharacters = True
            Exit Function
        End If
        If ch = """" Or ch = "<" Or ch = ">" Or ch = "|" Or ch = "?" Or ch = "*" Then
            HasIllegalPathCharacters = True
            Exit Function
        End If
        ' Colon is only allowed at index 2 for drive paths (e.g. C:\...)
        If ch = ":" And i <> 2 Then
            HasIllegalPathCharacters = True
            Exit Function
        End If
    Next i
End Function

Private Function HasDotSegments(ByRef segments() As String, ByVal startIdx As Long) As Boolean
    Dim i As Long
    For i = startIdx To UBound(segments)
        Dim seg As String
        seg = segments(i)
        If Len(seg) = 0 Or seg = "." Or seg = ".." Then
            HasDotSegments = True
            Exit Function
        End If
    Next i
End Function
