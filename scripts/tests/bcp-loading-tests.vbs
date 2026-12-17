Option Explicit
Const cGameName = "BcpLoadingTests"
Const tnob = 1
Dim fso, stream, client, errorNumber, errorDescription, assertions
Set fso = CreateObject("Scripting.FileSystemObject")
Set stream = fso.OpenTextFile(WScript.Arguments(0))
ExecuteGlobal stream.ReadAll
stream.Close
assertions = 0
Check useBcp = False, "Core loads without standalone dependency"
Glf_BcpUpdate
Glf_BcpSendEvent "ignored", Null
On Error Resume Next
Set client = Glf_CreateBcpController()
errorNumber = Err.Number: errorDescription = Err.Description
On Error GoTo 0
Check errorNumber = 513, "Missing dependency error"
Check InStr(errorDescription, "vpx-bcp.vbs") > 0, "Error names the dependency"
ExecuteGlobal "Function CreateVpxBcpController(): Set CreateVpxBcpController = New WrongVersion: End Function"
On Error Resume Next
Err.Clear
Set client = Glf_CreateBcpController()
errorNumber = Err.Number
On Error GoTo 0
Check errorNumber = 513, "Incompatible script API rejected"
WScript.Echo assertions & " assertions; 0 failures."
Class WrongVersion
    Public Property Get ApiVersion(): ApiVersion = 99: End Property
End Class
Sub Check(condition, label)
    assertions = assertions + 1
    If Not condition Then WScript.Echo "FAIL " & label: WScript.Quit 1
End Sub
