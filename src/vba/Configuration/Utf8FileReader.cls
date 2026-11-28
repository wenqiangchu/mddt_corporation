VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Utf8FileReader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements ITextReader

' Read UTF-8 file (with or without BOM) without creating or rewriting the file.
Public Function ReadAllText(ByVal filePath As String) As AppResult
    Dim res As New AppResult
    Dim stm As Object
    On Error GoTo ReadErr

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(filePath) Then
        res.Init False, "ConfigPathIsDirectory", "Configuration path points to a directory: '" & filePath & "'.", , "AccessDeniedOrMissing"
        Set ReadAllText = res
        Exit Function
    End If

    If Not fso.FileExists(filePath) Then
        res.Init False, "ConfigMissing", "Configuration file does not exist: '" & filePath & "'.", , "AccessDeniedOrMissing"
        Set ReadAllText = res
        Exit Function
    End If

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1 ' adTypeBinary
    stm.Open
    stm.LoadFromFile filePath

    Dim totalSize As Long
    totalSize = stm.Size
    If totalSize = 0 Then
        stm.Close
        res.Init True, "", "", ""
        Set ReadAllText = res
        Exit Function
    End If

    ' Check UTF-8 BOM (EF BB BF)
    Dim hasBom As Boolean
    If totalSize >= 3 Then
        Dim headerBytes() As Byte
        headerBytes = stm.Read(3)
        If headerBytes(0) = &HEF And headerBytes(1) = &HBB And headerBytes(2) = &HBF Then
            hasBom = True
        End If
    End If

    stm.Position = 0
    stm.Type = 2 ' adTypeText
    stm.Charset = "utf-8"
    Dim textContent As String
    textContent = stm.ReadText(-1)
    stm.Close
    Set stm = Nothing

    ' Strip leading U+FEFF if ADODB left BOM character
    If Len(textContent) > 0 Then
        If AscW(Left$(textContent, 1)) = -257 Or AscW(Left$(textContent, 1)) = &HFEFF Then
            textContent = Mid$(textContent, 2)
        End If
    End If

    res.Init True, "", "", textContent
    Set ReadAllText = res
    Exit Function

ReadErr:
    Dim errNum As Long
    Dim errDesc As String
    errNum = Err.Number
    errDesc = Err.Description
    Err.Clear
    On Error Resume Next
    If Not stm Is Nothing Then
        If stm.State <> 0 Then stm.Close
    End If
    On Error GoTo 0

    res.Init False, "ConfigUnreadable", "Failed to read configuration file '" & filePath & "' (Err#" & CStr(errNum) & "): " & errDesc, , "AccessDeniedOrMissing"
    Set ReadAllText = res
End Function

Private Function ITextReader_ReadAllText(ByVal filePath As String) As AppResult
    Set ITextReader_ReadAllText = ReadAllText(filePath)
End Function
