VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ConfigService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mReader As ITextReader
Private mProbe As IFileSystemProbe

Public Sub Initialize(ByVal reader As ITextReader, Optional ByVal probe As IFileSystemProbe = Nothing)
    Set mReader = reader
    Set mProbe = probe
End Sub

Public Function DefaultConfigPath() As String
    Dim localAppData As String
    localAppData = Trim$(Environ$("LOCALAPPDATA"))
    If Len(localAppData) = 0 Then
        DefaultConfigPath = ""
    Else
        If Right$(localAppData, 1) = "\" Then
            DefaultConfigPath = localAppData & "MDDTLock\config.ini"
        Else
            DefaultConfigPath = localAppData & "\MDDTLock\config.ini"
        End If
    End If
End Function

' Parse and validate config.ini without ever creating or modifying files.
' On success: Payload is a 1-based Collection of validated WorkbookPath strings in original file order.
Public Function LoadConfig(Optional ByVal configFilePath As String = vbNullString) As AppResult
    Dim res As New AppResult
    Dim targetConfig As String
    If Len(configFilePath) > 0 Then
        targetConfig = configFilePath
    Else
        targetConfig = DefaultConfigPath()
    End If

    If Len(targetConfig) = 0 Then
        res.Init False, "MissingLocalAppData", "LOCALAPPDATA environment variable is not set.", , "AccessDeniedOrMissing"
        Set LoadConfig = res
        Exit Function
    End If

    If mReader Is Nothing Then
        Dim defaultReader As New Utf8FileReader
        Set mReader = defaultReader
    End If

    Dim readRes As AppResult
    Set readRes = mReader.ReadAllText(targetConfig)
    If Not readRes.IsSuccess Then
        Set LoadConfig = readRes
        Exit Function
    End If

    Set LoadConfig = ParseConfigText(CStr(readRes.Payload))
End Function

Public Function ParseConfigText(ByVal rawText As String) As AppResult
    Dim res As New AppResult
    Dim normalized As String
    normalized = Replace(rawText, vbCrLf, vbLf)
    normalized = Replace(normalized, vbCr, vbLf)

    ' Strip leading UTF-8 BOM character if present in raw string
    If Len(normalized) > 0 Then
        If AscW(Left$(normalized, 1)) = -257 Or AscW(Left$(normalized, 1)) = &HFEFF Then
            normalized = Mid$(normalized, 2)
        End If
    End If

    If Len(PathValidator.TrimSpaceAndTab(normalized)) = 0 Then
        res.Init False, "EmptyConfig", "Configuration file is empty.", , "ValidationError"
        Set ParseConfigText = res
        Exit Function
    End If

    Dim lines() As String
    lines = Split(normalized, vbLf)

    Dim versionCount As Long
    Dim workbookPaths As New Collection
    Dim i As Long

    For i = LBound(lines) To UBound(lines)
        Dim trimmedLine As String
        trimmedLine = PathValidator.TrimSpaceAndTab(lines(i))
        If Len(trimmedLine) = 0 Then
            GoTo ContinueLoop
        End If

        ' Comments (# or ;) and INI section headers ([...]) are explicitly unsupported
        Dim firstChar As String
        firstChar = Left$(trimmedLine, 1)
        If firstChar = "#" Or firstChar = ";" Then
            res.Init False, "CommentsNotSupported", "Comments are not supported in config.ini (line " & CStr(i + 1) & ").", , "ValidationError"
            Set ParseConfigText = res
            Exit Function
        End If

        Dim eqPos As Long
        eqPos = InStr(1, lines(i), "=", vbBinaryCompare)
        If eqPos <= 0 Then
            res.Init False, "MalformedLine", "Missing '=' separator in config.ini (line " & CStr(i + 1) & ").", , "ValidationError"
            Set ParseConfigText = res
            Exit Function
        End If

        Dim rawKey As String
        Dim rawVal As String
        rawKey = PathValidator.TrimSpaceAndTab(Left$(lines(i), eqPos - 1))
        rawVal = PathValidator.TrimSpaceAndTab(Mid$(lines(i), eqPos + 1))

        If Len(rawKey) = 0 Then
            res.Init False, "EmptyKey", "Empty configuration key in config.ini (line " & CStr(i + 1) & ").", , "ValidationError"
            Set ParseConfigText = res
            Exit Function
        End If

        If StrComp(rawKey, "Version", vbTextCompare) = 0 Then
            versionCount = versionCount + 1
            If versionCount > 1 Then
                res.Init False, "DuplicateVersion", "Version key must appear at most once in config.ini.", , "ValidationError"
                Set ParseConfigText = res
                Exit Function
            End If
            If StrComp(rawVal, "2", vbBinaryCompare) <> 0 Then
                res.Init False, "UnsupportedVersion", "Unsupported config.ini Version '" & rawVal & "'; expected '2'.", , "ValidationError"
                Set ParseConfigText = res
                Exit Function
            End If
        ElseIf StrComp(rawKey, "WorkbookPath", vbTextCompare) = 0 Then
            Dim syntaxRes As AppResult
            Set syntaxRes = PathValidator.ValidateWorkbookPathSyntax(rawVal)
            If Not syntaxRes.IsSuccess Then
                Set ParseConfigText = syntaxRes
                Exit Function
            End If

            Dim cleanPath As String
            cleanPath = CStr(syntaxRes.Payload)

            ' Case-sensitive literal duplicate check (R-07 / §1)
            If ContainsCaseSensitiveLiteral(workbookPaths, cleanPath) Then
                res.Init False, "DuplicateWorkbookPath", "Duplicate WorkbookPath entry in config.ini: '" & cleanPath & "'.", , "ValidationError"
                Set ParseConfigText = res
                Exit Function
            End If

            If Not mProbe Is Nothing Then
                Dim reachRes As AppResult
                Set reachRes = PathValidator.ValidateWorkbookTargetReachable(cleanPath, mProbe)
                If Not reachRes.IsSuccess Then
                    Set ParseConfigText = reachRes
                    Exit Function
                End If
            End If

            workbookPaths.Add cleanPath
        Else
            res.Init False, "UnknownConfigKey", "Unknown key '" & rawKey & "' in config.ini (line " & CStr(i + 1) & ").", , "ValidationError"
            Set ParseConfigText = res
            Exit Function
        End If

ContinueLoop:
    Next i

    If versionCount = 0 Then
        res.Init False, "MissingVersion", "Missing required Version=2 entry in config.ini.", , "ValidationError"
        Set ParseConfigText = res
        Exit Function
    End If

    If workbookPaths.Count = 0 Then
        res.Init False, "MissingWorkbookPath", "At least one WorkbookPath entry is required in config.ini.", , "ValidationError"
        Set ParseConfigText = res
        Exit Function
    End If

    res.Init True, "", "", workbookPaths
    Set ParseConfigText = res
End Function

Private Function ContainsCaseSensitiveLiteral(ByVal items As Collection, ByVal candidate As String) As Boolean
    Dim existing As Variant
    For Each existing In items
        If StrComp(CStr(existing), candidate, vbBinaryCompare) = 0 Then
            ContainsCaseSensitiveLiteral = True
            Exit Function
        End If
    Next existing
End Function
