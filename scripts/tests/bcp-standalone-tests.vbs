' This suite runs without GLF, VPX, Godot or registered COM components.
Option Explicit
Dim fso, testDir, sourcePath, assertions, controller, transport, messages, message
Dim number, count, kwargs, value, priorLocale
Set fso = CreateObject("Scripting.FileSystemObject")
testDir = fso.GetParentFolderName(WScript.ScriptFullName)
sourcePath = fso.GetParentFolderName(testDir) & "\vpx-bcp.vbs"
If WScript.Arguments.Count > 0 Then sourcePath = WScript.Arguments(0)
assertions = 0
LoadScript sourcePath
If fso.FileExists(testDir & "\bcp-fakes.vbs") Then
    LoadScript testDir & "\bcp-fakes.vbs"
Else
    LoadScript testDir & "\fakes.vbs"
End If
Set controller = CreateVpxBcpController()
Check controller.ApiVersion = 1, "API version"
Check Not controller.Connected, "initial state"
messages = controller.GetMessages()
Check IsEmpty(messages), "disconnected receive preserves Empty"
Set transport = New RecordingTransport
Set controller.Transport = transport
controller.Connect 5050, "", True, "", ""
Check controller.Connected, "debug connected"
Check transport.Connection = "debug|5050", "debug route"
Check transport.Logging, "development logging"
controller.RegisterDisplay "dmd", 128, 32, 0, True
Check transport.DisplayArguments = "dmd|128|32|0|True", "display arguments"
controller.SendPlayerVariable "score", 1500, 1000, 3
Check LastMessage() = "player_variable?name=score&value=int:1500&prev_value=int:1000&change=int:500&player_num=int:3", "explicit player identity"
controller.ModeList "[]"
Check transport.Messages.Count = 1, "initial empty modes suppressed"
controller.ModeList "[[""base"",100]]"
Check LastMessage() = "mode_list?json={""running_modes"": [[""base"",100]]}", "explicit mode list"
count = transport.Messages.Count
controller.ModeList "[[""base"",100]]"
Check transport.Messages.Count = count, "mode cache"
controller.Reset
Check LastMessage() = "trigger?name=windowtitle", "reset commands"
controller.ModeList "[[""base"",100]]"
Check transport.Messages.Count = count + 2, "reset retains original mode cache"
controller.PlaySlide "base", "mode_some_mode_name", "", "play", 0, 100, Null
Check InStr(LastMessage(), "mode_some_mode_name") > 0, "standalone leaves context intact"
controller.ModeStop "mode_some_mode_name"
Check transport.Messages(transport.Messages.Count - 2) = "trigger?name=slides_clear&context=mode_some_mode_name", "standalone mode cleanup context"
controller.ModeStopWithContext "feature", "custom"
Check transport.Messages(transport.Messages.Count - 2) = "trigger?name=slides_clear&context=custom", "explicit cleanup context"
Set kwargs = CreateObject("Scripting.Dictionary")
kwargs.Add "points", 100: kwargs.Add "flag", True: kwargs.Add "missing", Null
controller.SendEvent "award", kwargs
Check LastMessage() = "trigger?name=award&points=int:100&flag=bool:True&missing=NoneType:", "typed event arguments"
For Each value In Array(100, 1.5, "text", True, Empty, Null)
    controller.SendMachineVariable "value", value, Empty
    Check InStr(LastMessage(), "machine_variable?name=value&value=") = 1, "scalar machine values"
Next
priorLocale = SetLocale(1031)
controller.SendMachineVariable "ratio", 1.5, 0.5
Check InStr(LastMessage(), "float:1,5") > 0, "locale serialization retained pending separate fix"
SetLocale priorLocale
Set message = New BcpTestMessage: message.Command = "first": transport.Incoming.Add 0, message
Set message = New BcpTestMessage: message.Command = "second": transport.Incoming.Add 1, message
messages = controller.GetMessages()
Check UBound(messages) = 1, "native drain count"
Check messages(0).Command = "first", "probe retains first message"
Check messages(1).Command = "second", "native order"
messages = controller.GetMessages()
Check UBound(messages) = -1, "native empty queue"
transport.FailRead = True
On Error Resume Next
messages = controller.GetMessages()
number = Err.Number
On Error GoTo 0
Check number = 902, "read failure does not fall back"
controller.Disconnect: controller.Disconnect
Check transport.Disconnects = 1, "idempotent disconnect"
count = transport.Messages.Count
controller.Send "ignored"
Check transport.Messages.Count = count, "disconnected sends suppressed"
controller.Connect 5052, "", False, "godot.exe", "project.godot"
Check transport.Connection = "project|5052|godot.exe|project.godot", "project route"
controller.Disconnect
controller.Connect 5053, "media.exe", False, "", ""
Check transport.Connection = "build|5053|media.exe", "build route"
controller.Disconnect
transport.FailConnect = True
On Error Resume Next
controller.Connect 5050, "", True, "", ""
number = Err.Number
On Error GoTo 0
Check number = 901, "connection error returned to host"
Check Not controller.Connected, "failed connection state"
Set transport = New LegacyTransport
Set controller = CreateVpxBcpController(): Set controller.Transport = transport
controller.Connect 5050, "", True, "", ""
Set message = New BcpTestMessage: message.Command = "legacy": transport.Incoming.Add 0, message
messages = controller.GetMessages()
Check messages(0).Command = "legacy", "legacy fallback"
Check transport.Calls = 1, "legacy poll once"
transport.EmptyQueue = True: messages = controller.GetMessages()
Check IsEmpty(messages), "legacy Empty preserved"
WScript.Echo assertions & " assertions; 0 failures."

Sub LoadScript(path)
    Dim stream: Set stream = fso.OpenTextFile(path)
    ExecuteGlobal stream.ReadAll
    stream.Close
End Sub
Sub Check(condition, label)
    assertions = assertions + 1
    If Not condition Then WScript.Echo "FAIL " & label: WScript.Quit 1
End Sub
Function LastMessage(): LastMessage = transport.Messages(transport.Messages.Count - 1): End Function
