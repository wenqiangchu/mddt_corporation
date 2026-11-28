VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IFileSystemProbe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Boundary interface for non-mutating path existence and directory checks.
Public Function InspectTargetPath(ByVal targetPath As String) As AppResult
    ' Payload string on success: "File", "Directory", or "Missing"
    ' Failure AppResult when inaccessible / permission denied / network error
End Function
