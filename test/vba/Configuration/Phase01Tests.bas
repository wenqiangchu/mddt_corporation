Attribute VB_Name = "Phase01Tests"
Option Explicit

Public Sub RunPhase01Tests()
    TestBc01_01_Utf8NoBomAndWithBom
    TestBc01_02_WhitespaceAndCaseAndOrder
    TestBc01_03_MissingUnreadableDoesNotCreate
    TestBc01_04_CommentsAndUnknownKeysRejected
    TestBc01_05_VersionValidation
    TestBc01_06_PathMissingOrInvalidOrDirectory
    TestBc01_07_DuplicateLiteralPathCaseSensitive
    TestBc01_08_AbsolutePathAcceptanceWithoutEnforcingUnc
    TestBc01_09_UserIdentityResolutionAndCompare
    TestBc01_10_UtcIsoParsing
    TestBc01_11_UtcAddMinutesOverflow
    TestBc01_12_TokenUniquenessAndNotPid
    TestBc01_13_AutoRecoverLocalOnly
    TestBc01_14_AppResultCategories
End Sub

Private Sub TestBc01_01_Utf8NoBomAndWithBom()
    TestAssert.BeginCase "BC-01-01", "Read UTF-8 config with and without BOM using real Utf8FileReader"
    On Error GoTo ErrHandler

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim tempDir As String
    tempDir = fso.GetSpecialFolder(2) & "\mddt_cfg_" & Replace(TokenGenerator.GenerateToken(), "{", "")
    tempDir = Replace(tempDir, "}", "")
    fso.CreateFolder tempDir

    Dim noBomPath As String
    Dim withBomPath As String
    noBomPath = tempDir & "\nobom.ini"
    withBomPath = tempDir & "\withbom.ini"

    Dim content As String
    content = "Version=2" & vbCrLf & "WorkbookPath=C:\shared\MDDT_Alpha.xlsx" & vbCrLf

    WriteBytesUtf8 noBomPath, content, False
    WriteBytesUtf8 withBomPath, content, True

    Dim reader As New Utf8FileReader
    Dim svc1 As New ConfigService
    svc1.Initialize reader
    Dim res1 As AppResult
    Set res1 = svc1.LoadConfig(noBomPath)

    Dim svc2 As New ConfigService
    svc2.Initialize reader
    Dim res2 As AppResult
    Set res2 = svc2.LoadConfig(withBomPath)

    TestAssert.AssertTrue res1.IsSuccess, "No-BOM UTF-8 config should parse successfully: " & res1.ErrorMessage
    TestAssert.AssertTrue res2.IsSuccess, "BOM UTF-8 config should parse successfully: " & res2.ErrorMessage
    If res1.IsSuccess And res2.IsSuccess Then
        Dim col1 As Collection, col2 As Collection
        Set col1 = res1.Payload
        Set col2 = res2.Payload
        TestAssert.AssertEqualLong 1, col1.Count, "Expected 1 path in no-BOM config"
        TestAssert.AssertEqualLong 1, col2.Count, "Expected 1 path in BOM config"
        TestAssert.AssertEqualString CStr(col1(1)), CStr(col2(1)), "BOM and no-BOM outputs must match"
    End If

    fso.DeleteFolder tempDir, True
    TestAssert.EndCase
    Exit Sub
ErrHandler:
    On Error Resume Next
    If Not fso Is Nothing Then If fso.FolderExists(tempDir) Then fso.DeleteFolder tempDir, True
    TestAssert.FailUnexpectedError "BC-01-01"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_02_WhitespaceAndCaseAndOrder()
    TestAssert.BeginCase "BC-01-02", "Blank lines, case-insensitive keys, space/tab trimming, preserve order"
    Dim fakeReader As New FakeTextReader
    fakeReader.ConfigureText vbCrLf & _
        "   " & vbTab & "version" & vbTab & " = " & vbTab & "2   " & vbCrLf & _
        vbTab & "WORKBOOKPATH =   Z:\team\First.xlsx" & vbTab & vbCrLf & _
        vbCrLf & _
        "  workbookpath=\\server\share\Second.xlsx  " & vbCrLf

    Dim svc As New ConfigService
    svc.Initialize fakeReader
    Dim res As AppResult
    Set res = svc.LoadConfig("C:\dummy\config.ini")

    TestAssert.AssertTrue res.IsSuccess, "Mixed case and trimmed config should succeed: " & res.ErrorMessage
    If res.IsSuccess Then
        Dim paths As Collection
        Set paths = res.Payload
        TestAssert.AssertEqualLong 2, paths.Count, "Should preserve 2 paths"
        TestAssert.AssertEqualString "Z:\team\First.xlsx", CStr(paths(1)), "First path order mismatch"
        TestAssert.AssertEqualString "\\server\share\Second.xlsx", CStr(paths(2)), "Second path order mismatch"
    End If
    TestAssert.EndCase
End Sub

Private Sub TestBc01_03_MissingUnreadableDoesNotCreate()
    TestAssert.BeginCase "BC-01-03", "Missing or unreadable config fails and never creates config.ini"
    On Error GoTo ErrHandler

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim missingPath As String
    missingPath = fso.GetSpecialFolder(2) & "\nonexistent_mddt_" & Replace(TokenGenerator.GenerateToken(), "-", "") & "\config.ini"

    Dim realReader As New Utf8FileReader
    Dim svc As New ConfigService
    svc.Initialize realReader
    Dim resMissing As AppResult
    Set resMissing = svc.LoadConfig(missingPath)

    TestAssert.AssertFalse resMissing.IsSuccess, "Missing config must fail"
    TestAssert.AssertEqualString "ConfigMissing", resMissing.ErrorCode, "Expected ConfigMissing error code"
    TestAssert.AssertFalse fso.FileExists(missingPath), "Loader must never create missing config.ini"

    Dim fakeReader As New FakeTextReader
    fakeReader.ConfigureFailure "ConfigUnreadable", "Access denied reading config"
    Dim svcFake As New ConfigService
    svcFake.Initialize fakeReader
    Dim resDenied As AppResult
    Set resDenied = svcFake.LoadConfig("C:\locked\config.ini")
    TestAssert.AssertFalse resDenied.IsSuccess, "Unreadable config must fail"
    TestAssert.AssertEqualString "AccessDeniedOrMissing", resDenied.ErrorCategory, "Expected AccessDeniedOrMissing category"

    TestAssert.EndCase
    Exit Sub
ErrHandler:
    TestAssert.FailUnexpectedError "BC-01-03"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_04_CommentsAndUnknownKeysRejected()
    TestAssert.BeginCase "BC-01-04", "Reject # or ; comment lines, missing '=', and unknown keys"
    Dim svc As New ConfigService

    Dim resHash As AppResult
    Set resHash = svc.ParseConfigText("Version=2" & vbCrLf & "# comment" & vbCrLf & "WorkbookPath=C:\a.xlsx")
    TestAssert.AssertFalse resHash.IsSuccess, "# comment must be rejected"
    TestAssert.AssertEqualString "CommentsNotSupported", resHash.ErrorCode, "Expected CommentsNotSupported for #"

    Dim resSemi As AppResult
    Set resSemi = svc.ParseConfigText("Version=2" & vbCrLf & "; comment" & vbCrLf & "WorkbookPath=C:\a.xlsx")
    TestAssert.AssertFalse resSemi.IsSuccess, "; comment must be rejected"

    Dim resNoEq As AppResult
    Set resNoEq = svc.ParseConfigText("Version=2" & vbCrLf & "BadLineWithoutEquals")
    TestAssert.AssertFalse resNoEq.IsSuccess, "Line without '=' must be rejected"
    TestAssert.AssertEqualString "MalformedLine", resNoEq.ErrorCode, "Expected MalformedLine"

    Dim resUnknown As AppResult
    Set resUnknown = svc.ParseConfigText("Version=2" & vbCrLf & "Timeout=30" & vbCrLf & "WorkbookPath=C:\a.xlsx")
    TestAssert.AssertFalse resUnknown.IsSuccess, "Unknown key must be rejected"
    TestAssert.AssertEqualString "UnknownConfigKey", resUnknown.ErrorCode, "Expected UnknownConfigKey"

    TestAssert.EndCase
End Sub

Private Sub TestBc01_05_VersionValidation()
    TestAssert.BeginCase "BC-01-05", "Reject missing Version, non-2 Version, and duplicate Version"
    Dim svc As New ConfigService

    Dim r1 As AppResult
    Set r1 = svc.ParseConfigText("WorkbookPath=C:\a.xlsx")
    TestAssert.AssertFalse r1.IsSuccess, "Missing Version must fail"
    TestAssert.AssertEqualString "MissingVersion", r1.ErrorCode, "Expected MissingVersion"

    Dim r2 As AppResult
    Set r2 = svc.ParseConfigText("Version=1" & vbCrLf & "WorkbookPath=C:\a.xlsx")
    TestAssert.AssertFalse r2.IsSuccess, "Version=1 must fail"
    TestAssert.AssertEqualString "UnsupportedVersion", r2.ErrorCode, "Expected UnsupportedVersion"

    Dim r3 As AppResult
    Set r3 = svc.ParseConfigText("Version=2" & vbCrLf & "version=2" & vbCrLf & "WorkbookPath=C:\a.xlsx")
    TestAssert.AssertFalse r3.IsSuccess, "Duplicate Version must fail"
    TestAssert.AssertEqualString "DuplicateVersion", r3.ErrorCode, "Expected DuplicateVersion"

    TestAssert.EndCase
End Sub

Private Sub TestBc01_06_PathMissingOrInvalidOrDirectory()
    TestAssert.BeginCase "BC-01-06", "Reject missing WorkbookPath, empty path, relative path, or directory path"
    Dim probe As New FakeFileSystemProbe
    probe.SetPathState "C:\folder\sub", "Directory"
    probe.SetPathState "C:\missing\mddt.xlsx", "Missing"

    Dim fakeReader As New FakeTextReader
    Dim svc As New ConfigService
    svc.Initialize fakeReader, probe

    Dim rNone As AppResult
    Set rNone = svc.ParseConfigText("Version=2")
    TestAssert.AssertFalse rNone.IsSuccess, "Missing WorkbookPath must fail"
    TestAssert.AssertEqualString "MissingWorkbookPath", rNone.ErrorCode, "Expected MissingWorkbookPath"

    Dim rEmpty As AppResult
    Set rEmpty = svc.ParseConfigText("Version=2" & vbCrLf & "WorkbookPath=   ")
    TestAssert.AssertFalse rEmpty.IsSuccess, "Empty WorkbookPath must fail"
    TestAssert.AssertEqualString "EmptyWorkbookPath", rEmpty.ErrorCode, "Expected EmptyWorkbookPath"

    Dim rRel As AppResult
    Set rRel = svc.ParseConfigText("Version=2" & vbCrLf & "WorkbookPath=relative\mddt.xlsx")
    TestAssert.AssertFalse rRel.IsSuccess, "Relative WorkbookPath must fail"
    TestAssert.AssertEqualString "RelativePathRejected", rRel.ErrorCode, "Expected RelativePathRejected"

    Dim rDir As AppResult
    Set rDir = svc.ParseConfigText("Version=2" & vbCrLf & "WorkbookPath=C:\folder\sub")
    TestAssert.AssertFalse rDir.IsSuccess, "Directory WorkbookPath must fail"
    TestAssert.AssertEqualString "PathIsDirectory", rDir.ErrorCode, "Expected PathIsDirectory"

    Dim rMiss As AppResult
    Set rMiss = svc.ParseConfigText("Version=2" & vbCrLf & "WorkbookPath=C:\missing\mddt.xlsx")
    TestAssert.AssertFalse rMiss.IsSuccess, "Non-existent WorkbookPath must fail"
    TestAssert.AssertEqualString "TargetFileMissing", rMiss.ErrorCode, "Expected TargetFileMissing"

    TestAssert.EndCase
End Sub

Private Sub TestBc01_07_DuplicateLiteralPathCaseSensitive()
    TestAssert.BeginCase "BC-01-07", "Reject exact case-sensitive duplicate path; allow different casing or UNC+drive coexistence"
    Dim svc As New ConfigService

    Dim rDup As AppResult
    Set rDup = svc.ParseConfigText("Version=2" & vbCrLf & "WorkbookPath=Z:\meta\MDDT.xlsx" & vbCrLf & "WorkbookPath=Z:\meta\MDDT.xlsx")
    TestAssert.AssertFalse rDup.IsSuccess, "Exact literal duplicate must fail"
    TestAssert.AssertEqualString "DuplicateWorkbookPath", rDup.ErrorCode, "Expected DuplicateWorkbookPath"

    Dim rDiffCase As AppResult
    Set rDiffCase = svc.ParseConfigText("Version=2" & vbCrLf & "WorkbookPath=Z:\meta\MDDT.xlsx" & vbCrLf & "WorkbookPath=z:\meta\mddt.xlsx" & vbCrLf & "WorkbookPath=\\srv\share\MDDT.xlsx")
    TestAssert.AssertTrue rDiffCase.IsSuccess, "Case-different literal and UNC+drive alias should both be retained without aliasing"
    If rDiffCase.IsSuccess Then
        Dim col As Collection
        Set col = rDiffCase.Payload
        TestAssert.AssertEqualLong 3, col.Count, "Expected 3 retained paths"
    End If

    TestAssert.EndCase
End Sub

Private Sub TestBc01_08_AbsolutePathAcceptanceWithoutEnforcingUnc()
    TestAssert.BeginCase "BC-01-08", "Accept both UNC and drive-letter absolute paths without enforcing UNC"
    Dim svc As New ConfigService
    Dim res As AppResult
    Set res = svc.ParseConfigText( _
        "Version=2" & vbCrLf & _
        "WorkbookPath=D:\local_test\MDDT.xlsx" & vbCrLf & _
        "WorkbookPath=Z:\mapped\MDDT2.xlsx" & vbCrLf & _
        "WorkbookPath=\\fileserver\share\MDDT3.xlsx")

    TestAssert.AssertTrue res.IsSuccess, "Local drive, mapped drive, and UNC absolute paths must all pass syntax check"
    If res.IsSuccess Then
        Dim col As Collection
        Set col = res.Payload
        TestAssert.AssertEqualLong 3, col.Count, "Expected 3 valid paths"
        TestAssert.AssertEqualString "D:\local_test\MDDT.xlsx", CStr(col(1)), "Drive path preserved"
        TestAssert.AssertEqualString "\\fileserver\share\MDDT3.xlsx", CStr(col(3)), "UNC path preserved"
    End If
    TestAssert.EndCase
End Sub

Private Sub TestBc01_09_UserIdentityResolutionAndCompare()
    TestAssert.BeginCase "BC-01-09", "Resolve username without Domain, reject empty, compare case-insensitively"
    Dim rEmpty As AppResult
    Set rEmpty = UserIdentity.ResolveWindowsUsername("   ", True)
    TestAssert.AssertFalse rEmpty.IsSuccess, "Empty username must fail"

    Dim rDomain As AppResult
    Set rDomain = UserIdentity.ResolveWindowsUsername("CORP\Alice.Wang", True)
    TestAssert.AssertTrue rDomain.IsSuccess, "Domain-prefixed username should normalize cleanly"
    TestAssert.AssertEqualString "Alice.Wang", CStr(rDomain.Payload), "Domain prefix should be stripped"

    TestAssert.AssertTrue UserIdentity.IsSameUser("alice.wang", "ALICE.WANG"), "User comparison must be case-insensitive"
    TestAssert.AssertTrue UserIdentity.IsSameUser("CORP\Alice.Wang", "alice.wang"), "Normalized domain user should match bare user"
    TestAssert.AssertFalse UserIdentity.IsSameUser("alice", "bob"), "Different users must not match"
    TestAssert.AssertFalse UserIdentity.IsSameUser("", "alice"), "Blank user must never match"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_10_UtcIsoParsing()
    TestAssert.BeginCase "BC-01-10", "Parse valid ISO-8601 UTC and reject invalid formats/dates"
    Dim okRes As AppResult
    Set okRes = UtcClock.ParseIsoUtc("2026-11-28T10:15:30Z")
    TestAssert.AssertTrue okRes.IsSuccess, "Valid ISO UTC should parse"
    TestAssert.AssertEqualString "2026-11-28T10:15:30Z", UtcClock.FormatIsoUtc(CDate(okRes.Payload)), "Round-trip format mismatch"

    Dim badLen As AppResult
    Set badLen = UtcClock.ParseIsoUtc("2026-11-28 10:15:30")
    TestAssert.AssertFalse badLen.IsSuccess, "Missing T/Z must fail"

    Dim badRollover As AppResult
    Set badRollover = UtcClock.ParseIsoUtc("2026-02-30T10:00:00Z")
    TestAssert.AssertFalse badRollover.IsSuccess, "Invalid calendar date Feb 30 must fail"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_11_UtcAddMinutesOverflow()
    TestAssert.BeginCase "BC-01-11", "Detect arithmetic overflow when adding huge maintenance duration minutes"
    Dim baseDt As Date
    baseDt = CDate(UtcClock.ParseIsoUtc("2026-11-28T12:00:00Z").Payload)

    Dim okRes As AppResult
    Set okRes = UtcClock.AddMinutesSafe(baseDt, 30)
    TestAssert.AssertTrue okRes.IsSuccess, "Adding 30 minutes must succeed"
    TestAssert.AssertEqualString "2026-11-28T12:30:00Z", UtcClock.FormatIsoUtc(CDate(okRes.Payload)), "30-minute addition mismatch"

    Dim overflowRes As AppResult
    Set overflowRes = UtcClock.AddMinutesSafe(baseDt, 9999999999#)
    TestAssert.AssertFalse overflowRes.IsSuccess, "Extreme minute count must fail with overflow"
    TestAssert.AssertEqualString "UtcOverflow", overflowRes.ErrorCode, "Expected UtcOverflow error code"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_12_TokenUniquenessAndNotPid()
    TestAssert.BeginCase "BC-01-12", "Generated tokens are unique GUIDs and not equal to PID"
    Dim t1 As String, t2 As String
    t1 = TokenGenerator.GenerateToken()
    t2 = TokenGenerator.GenerateToken()

    TestAssert.AssertTrue Len(t1) = 36, "Token should be 36-char UUID string, got len=" & CStr(Len(t1))
    TestAssert.AssertTrue StrComp(t1, t2, vbBinaryCompare) <> 0, "Consecutive tokens must be distinct"
    TestAssert.AssertTrue InStr(1, t1, "-", vbBinaryCompare) > 0, "Token must be GUID-formatted, not PID"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_13_AutoRecoverLocalOnly()
    TestAssert.BeginCase "BC-01-13", "Tool Workbook disables own AutoRecover without mutating global Application.AutoRecover"
    Dim origGlobal As Boolean
    origGlobal = Application.AutoRecover.Enabled

    Dim ctx As New WorkbookContext
    Dim res As AppResult
    Set res = ctx.InitializeContext(ThisWorkbook)

    TestAssert.AssertTrue res.IsSuccess, "ThisWorkbook context init must succeed: " & res.ErrorMessage
    TestAssert.AssertFalse ThisWorkbook.EnableAutoRecover, "ThisWorkbook.EnableAutoRecover must be False"
    TestAssert.AssertTrue (Application.AutoRecover.Enabled = origGlobal), "Global Application.AutoRecover.Enabled must remain untouched"
    TestAssert.AssertTrue (ctx.WorkbookInstance Is ThisWorkbook), "Context must bind explicitly to owning workbook"
    TestAssert.AssertEqualString "Base", ctx.BaseSheet.Name, "Base worksheet must be bound"
    TestAssert.AssertEqualString "Local", ctx.LocalSheet.Name, "Local worksheet must be bound"
    TestAssert.EndCase
End Sub

Private Sub TestBc01_14_AppResultCategories()
    TestAssert.BeginCase "BC-01-14", "AppResult preserves error categories, codes, and payloads"
    Dim res As New AppResult
    res.Init False, "GateBusy", "Gate held by bob", , "ConflictOrBusy"
    TestAssert.AssertFalse res.IsSuccess, "Failure result IsSuccess must be False"
    TestAssert.AssertEqualString "ConflictOrBusy", res.ErrorCategory, "Category mismatch"
    TestAssert.AssertEqualString "GateBusy", res.ErrorCode, "Code mismatch"
    TestAssert.AssertEqualString "Gate held by bob", res.ErrorMessage, "Message mismatch"
    TestAssert.EndCase
End Sub

Private Sub WriteBytesUtf8(ByVal filePath As String, ByVal text As String, ByVal includeBom As Boolean)
    Dim stmText As Object
    Set stmText = CreateObject("ADODB.Stream")
    stmText.Type = 2
    stmText.Charset = "utf-8"
    stmText.Open
    stmText.WriteText text

    Dim stmBin As Object
    Set stmBin = CreateObject("ADODB.Stream")
    stmBin.Type = 1
    stmBin.Open

    stmText.Position = 0
    stmText.Type = 1
    Dim allBytes() As Byte
    allBytes = stmText.Read()
    stmText.Close

    If includeBom Then
        stmBin.Write allBytes
    Else
        ' Skip first 3 bytes (ADODB UTF-8 BOM EF BB BF)
        Dim hasBom As Boolean
        If UBound(allBytes) >= 2 Then
            If allBytes(0) = &HEF And allBytes(1) = &HBB And allBytes(2) = &HBF Then
                hasBom = True
            End If
        End If
        If hasBom And UBound(allBytes) >= 3 Then
            Dim noBom() As Byte
            ReDim noBom(0 To UBound(allBytes) - 3)
            Dim k As Long
            For k = 3 To UBound(allBytes)
                noBom(k - 3) = allBytes(k)
            Next k
            stmBin.Write noBom
        ElseIf Not hasBom Then
            stmBin.Write allBytes
        End If
    End If

    stmBin.SaveToFile filePath, 2
    stmBin.Close
End Sub
