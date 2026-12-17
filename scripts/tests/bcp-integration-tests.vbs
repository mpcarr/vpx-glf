' Executes an instrumented production bundle. stdout is compared with the
' frozen pre-extraction implementation, including message order and state.
Const cGameName = "BcpIntegrationTests"
Const tnob = 1
Dim gameTime: gameTime = 0
Dim fso, testDir, transport, assertions, reports, scenario, Table1, swTrough1
Set fso = CreateObject("Scripting.FileSystemObject")
testDir = fso.GetParentFolderName(WScript.ScriptFullName)
assertions = 0: reports = 0
LoadScript testDir & "\bcp-fakes.vbs"
Set transport = New RecordingTransport
LoadScript WScript.Arguments(0)
scenario = WScript.Arguments(1)
Check useBcp = False, "starts disabled"
Glf_BcpUpdate
Glf_BcpSendEvent "ignored", Null
bcpDebug = True
bcpDisplaySettings.Add "name", "dmd"
bcpDisplaySettings.Add "width", 128
bcpDisplaySettings.Add "height", 32
bcpDisplaySettings.Add "id", 0
bcpDisplaySettings.Add "dmdstyle", True

Select Case scenario
    Case "game": GameScenario
    Case "media": MediaScenario
    Case "legacy": LegacyScenario
    Case "options": OptionsScenario
    Case "timer": TimerScenario
    Case "exit": ExitScenario
    Case "custom-send"
        Set bcpController = New SendOnlyController
        useBcp = True
        Glf_BcpSendEvent "custom", Null
        Check transport.Messages(0) = "trigger?name=custom", "existing custom Send implementation works"
    Case Else: FailureScenario scenario
End Select
Dim item
For Each item In transport.Messages.Items
    WScript.Echo "SEND " & item
Next
WScript.Echo "STATE enabled=" & useBcp & "; null=" & IsNull(bcpController) & "; subscription=" & glf_monitor_player_vars & "; reports=" & reports
WScript.Echo assertions & " assertions; 0 failures."

Sub LoadScript(path)
    Dim stream: Set stream = fso.OpenTextFile(path)
    ExecuteGlobal stream.ReadAll
    stream.Close
End Sub
Function BcpTestCreateTransport(): Set BcpTestCreateTransport = transport: End Function
Function BcpTestReportError(message)
    reports = reports + 1
    WScript.Echo "ERROR " & message
End Function
Sub Check(condition, label)
    assertions = assertions + 1
    If Not condition Then WScript.Echo "FAIL " & label: WScript.Quit 1
End Sub
Sub State(label, value): WScript.Echo "STATE " & label & "=" & value: End Sub
Sub QueueMessage(command, key, value)
    Dim message: Set message = New BcpTestMessage
    message.Command = command
    message.Values.Add key, value
    transport.Incoming.Add transport.Incoming.Count, message
End Sub
Sub Connect()
    Glf_ConnectToBCPMediaController Null
    Check useBcp, "connection enables GLF"
    State "connection", transport.Connection
    State "logging", transport.Logging
    State "display", transport.DisplayArguments
End Sub
Sub FlushEvents()
    Dim key, pass
    For pass = 1 To 50
        If glf_dispatch_await.Count = 0 And glf_dispatch_handlers_await.Count = 0 Then Exit Sub
        For Each key In glf_dispatch_await.Keys
            RunDispatchPinEvent key, glf_dispatch_await(key)
            glf_dispatch_await.Remove key
        Next
        Glf_RunHandlers 0
    Next
    Check False, "event queue terminates"
End Sub

Sub GameScenario()
    Connect
    Check glf_pinEvents("player_added").Exists("bcp_player_added"), "original player listener retained"
    Dim machine: Set machine = New MachineValue: machine.Value = 0
    glf_machine_vars.Add "last_game_players", machine
    Glf_AddPlayer: FlushEvents
    Glf_AddPlayer: FlushEvents
    Glf_AddPlayer: FlushEvents
    Glf_AddPlayer: FlushEvents
    Check glf_playerState.Count = 4, "four players"
    glf_currentPlayer = "PLAYER 2"
    GlfVpxBcpControllerEventHandler Array(Array("next_player"), Null)
    QueueMessage "monitor_start", "category", "player_vars"
    QueueMessage "monitor_start", "category", "machine_vars"
    QueueMessage "register_trigger", "event", "award"
    QueueMessage "trigger", "name", "presentation_complete"
    glf_running_modes = "[""base"", 100],"
    Glf_BcpUpdate
    Check glf_monitor_player_vars, "player subscription"
    State "queued inbound events", Join(glf_dispatch_await.Keys, "|")
    SetPlayerState "score", 2000
    Set glf_plunger = New TestPlunger: Set swTrough1 = New TestTrough
    Dim ballArgs: Set ballArgs = GlfKwargs(): ballArgs.Add "new_ball", True
    Glf_TroughReleaseBall Array(Null, ballArgs)
    Check glf_BIP = 1, "ball-start snapshot path"
    Glf_BcpSendMachineVar "credits", 4, 3
    Dim kwargs: Set kwargs = GlfKwargs(): kwargs.Add "points", 100
    Glf_BcpSendEvent "award", kwargs
    Glf_BcpSendEvent "plain", Null
    GlfVpxBcpControllerEventHandler Array(Array("ball_end"), Null)
    Glf_BcpUpdate
    QueueMessage "hello", "RawMessage", "hello"
    Glf_BcpUpdate
    glf_running_modes = "": Glf_BcpUpdate
    bcpController.Disconnect
    State "listeners after disconnect", glf_pinEvents("player_added").Count
    State "disconnects", transport.Disconnects
    Glf_BcpSendEvent "ignored", Null
    GlfVpxBcpControllerEventHandler Array(Array("ball_end"), Null)
    Glf_ConnectToBCPMediaController Null
    State "listeners after reconnect", glf_pinEvents("player_added").Count
End Sub

Sub MediaScenario()
    Connect
    Dim kwargs: Set kwargs = GlfKwargs()
    kwargs.Add "points", 100
    kwargs.Add "ratio", 1.5
    kwargs.Add "label", "a""b" & vbLf & "c"
    kwargs.Add "flag", True
    bcpController.PlaySlide "base", "mode_some_mode_name", "start", "play", 2.5, 110, kwargs
    bcpController.PlaySlide "base", "mode_base", "", "remove", 0, 100, Null
    bcpController.RemoveSlide "base"
    bcpController.PlayWidget "score", "mode_some_mode_name", "", 20, Empty
    bcpController.PlayWidget "score", "mode_base", "", 20, 1.5
    bcpController.PlaySound "music", "mode_some_mode_name", "", 100
    bcpController.StopSound "music"
    bcpController.SlidesClear "mode_some_mode_name"
    bcpController.ModeStart "some_mode_name", 100
    bcpController.ModeStop "some_mode_name"
    bcpController.ModeList
    Dim previousLocale: previousLocale = SetLocale(1031)
    bcpController.PlaySlide "locale", "mode_base", "", "play", 1.5, 10, kwargs
    Glf_BcpSendMachineVar "ratio", 1.5, 0.5
    SetLocale previousLocale
    ' Exercise actual GLF media players as well as the compatibility API.
    Dim mode, slide, widget, sound, settings, bus
    Set mode = (New Mode)("some_mode_name", 100)
    Set slide = mode.SlidePlayer.EventName("show_slide")
    slide.Slide = "base": slide.Expire = 2: slide.Priority = 10
    mode.SlidePlayer.Play "show_slide", kwargs
    Set widget = mode.WidgetPlayer.EventName("show_widget")
    widget.Widget = "score": widget.Priority = 20
    mode.WidgetPlayer.Play "show_widget"
    Dim show, showSettings, runningShow
    Set show = New TestShow
    show.Step.SlidesInStep.Add "slide", slide
    show.Step.WidgetsInStep.Add "widget", widget
    Set showSettings = New TestShowSettings: Set showSettings.Show = show
    Set runningShow = New TestRunningShow: Set runningShow.ShowSettings = showSettings
    runningShow.Mode = "mode_some_mode_name": runningShow.Priority = 100
    GlfShowStepHandler Array(runningShow)
    mode.StartMode: mode.Started: Glf_BcpUpdate
    mode.StopMode: mode.Stopped: Glf_BcpUpdate
    Set sound = New TestSound
    Set settings = New TestSoundSettings: Set settings.Sound = sound
    settings.Mode = "mode_some_mode_name"
    Set bus = CreateGlfSoundBus("music"): bus.SystemType = "bcp"
    bus.Play settings: bus.StopSoundWithKey sound.File
    bcpController.Disconnect
    bcpDebug = False: bcpLocalPathToGodot = "godot.exe": bcpLocalPathToProject = "project.godot"
    Connect
    bcpController.Disconnect
    glf_production_mode = True: bcpExeName = "table.exe"
    Connect
    Check transport.Connection = "build|5050|table.exe", "production connection"
End Sub

Sub LegacyScenario()
    Set transport = New LegacyTransport
    bcpDisplaySettings.RemoveAll
    Glf_ConnectToBCPMediaController Null
    transport.EmptyQueue = True
    glf_running_modes = "[""base"",100],": Glf_BcpUpdate
    Check transport.Messages.Count = 0, "legacy Empty suppresses mode update"
    transport.EmptyQueue = False
    QueueMessage "hello", "RawMessage", "hello"
    Glf_BcpUpdate
    transport.Incoming.RemoveAll
    Glf_BcpUpdate
    State "legacy polls", transport.Calls
    Dim messages: messages = BcpDrainMessages(transport)
    Check IsArray(messages), "public drain helper retained"
End Sub

Sub OptionsScenario()
    Set Table1 = New TestTable
    Set glf_game = New TestGame
    Table1.BcpEnabled = 1: Glf_Options Null
    State "startup deadline", delayQueueMap("start_glf_bcp")
    Table1.BcpEnabled = 0: Glf_Options Null
    State "pending after disable", delayQueueMap.Exists("start_glf_bcp")
    gameTime = 501: DelayTick
    Check useBcp, "original delayed-start behavior retained"
    glf_monitor_player_vars = True
    Glf_Options Null
    State "listener after disable", glf_pinEvents("player_added").Count
    Dim number
    On Error Resume Next
    GlfVpxBcpControllerEventHandler Array(Array("ball_end"), Null)
    number = Err.Number
    On Error GoTo 0
    State "queued callback error", number
    Table1.BcpEnabled = 1: Glf_Options Null
    gameTime = 1002: DelayTick
    State "listener after reenable", glf_pinEvents("player_added").Count
End Sub

Sub TimerScenario()
    Connect
    QueueMessage "hello", "RawMessage", "hello"
    gameTime = 299: Glf_GameTimer_Timer
    Check transport.ReadCalls = 0, "no poll before 300 ms"
    gameTime = 300: Glf_GameTimer_Timer
    Check transport.ReadCalls = 2, "poll at 300 ms drains hello"
    gameTime = 599: Glf_GameTimer_Timer
    Check transport.ReadCalls = 2, "no early second poll"
    gameTime = 600: Glf_GameTimer_Timer
    Check transport.ReadCalls = 3, "second poll at 600 ms"
    State "last poll", glf_lastBcpExecutionTime
End Sub

Sub ExitScenario()
    Connect
    Glf_Exit
    Check IsNull(bcpController), "exit releases controller"
    Check transport.Disconnects = 1, "exit disconnects once"
    State "exit events", Join(glf_dispatch_await.Keys, "|")
End Sub

Sub FailureScenario(kind)
    Dim number
    Select Case kind
        Case "fail-connect": transport.FailConnect = True
        Case "fail-logging": transport.FailLogging = True
        Case "fail-display": transport.FailDisplay = True
    End Select
    On Error Resume Next
    Glf_ConnectToBCPMediaController Null
    number = Err.Number
    On Error GoTo 0
    State "startup error", number
    State "connection", transport.Connection
    State "listeners", glf_pinEvents("player_added").Count
    State "initial enabled", useBcp
    State "initial reports", reports
    bcpController.Send "probe"
    If kind = "fail-disconnect" Then transport.FailDisconnect = True
    On Error Resume Next
    Err.Clear
    bcpController.Disconnect
    number = Err.Number
    On Error GoTo 0
    State "disconnect error", number
    State "disconnects", transport.Disconnects
    bcpController.Send "after_disconnect"
    Check glf_pinEvents("player_added").Exists("bcp_player_added"), "listener lifecycle unchanged"
End Sub

Class MachineValue
    Public Value, Persist
End Class
Class TestTable
    Public BcpEnabled
    Public Function [Option](name, minimum, maximum, stepSize, defaultValue, flags, labels)
        [Option] = defaultValue
        If name = "Glf Backbox Control Protocol" Then [Option] = BcpEnabled
    End Function
End Class
Class TestGame
    Public BallsPerGame
End Class
Class TestSound
    Public NameRaw, File, EventsWhenStopped
    Private Sub Class_Initialize()
        NameRaw = "music": File = "music.ogg"
        Set EventsWhenStopped = CreateObject("Scripting.Dictionary")
    End Sub
End Class
Class TestSoundSettings
    Public Sound, Mode
End Class
Class SendOnlyController
    Public Sub Send(message): transport.Send message: End Sub
End Class
Class TestPlunger
    Public AddIncomingBalls
End Class
Class TestTrough
    Public Property Get BallCntOver(): BallCntOver = 1: End Property
    Public Sub Kick(angle, speed): End Sub
End Class
Class TestShow
    Public [Step]
    Private Sub Class_Initialize()
        Set [Step] = (New GlfShowStep)()
        [Step].Duration = -1
    End Sub
    Public Function StepAtIndex(index): Set StepAtIndex = [Step]: End Function
End Class
Class TestShowSettings
    Public Show, Priority
    Private Sub Class_Initialize(): Priority = 5: End Sub
End Class
Class TestRunningShow
    Public ShowSettings, CurrentStep, Mode, Priority
End Class
