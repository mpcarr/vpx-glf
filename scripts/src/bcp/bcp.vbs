' GLF compatibility adapter for VPX BCP script API v1.
' Keep lifecycle and context conventions here; the standalone client owns BCP.

Function Glf_CreateBcpController()
    Dim factory, errorNumber, controller
    On Error Resume Next
    Err.Clear
    Set factory = GetRef("CreateVpxBcpController")
    errorNumber = Err.Number
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise 513, "GLF BCP", "Include vpx-bcp.vbs before enabling BCP with vpx-glf-core.vbs."
    Set controller = factory()
    If controller.ApiVersion <> 1 Then Err.Raise 513, "GLF BCP", "GLF requires VPX BCP script API v1."
    ' The optional table callback supplies a transport before the client connects.
    If Not glf_bcpTransportFactory Is Nothing Then
        Set controller.Transport = glf_bcpTransportFactory()
    End If
    Set Glf_CreateBcpController = controller
End Function

Class GlfVpxBcpController
    Private m_bcpController, m_connected

    Public default Function init(port, backboxCommand)
        On Error Resume Next

        Set m_bcpController = Glf_CreateBcpController()
        m_bcpController.Connect port, backboxCommand, bcpDebug, bcpLocalPathToGodot, bcpLocalPathToProject

        m_connected = True
        useBcp = True    
        AddPinEventListener "player_added", "bcp_player_added", "GlfVpxBcpControllerEventHandler", 50, Array("player_added")
        AddPinEventListener "next_player", "bcp_player_next_player", "GlfVpxBcpControllerEventHandler", 50, Array("next_player")
        AddPinEventListener "game_started", "bcp_player_next_player", "GlfVpxBcpControllerEventHandler", 50, Array("next_player")
        AddPinEventListener "ball_ended", "bcp_player_ball_end", "GlfVpxBcpControllerEventHandler", 50, Array("ball_end")
        If Err Then MsgBox("Can not start VPX BCP Controller") : m_connected = False
        Set Init = Me
	End Function

    Public Sub RegisterDisplay(name, width, height, id, dmdstyle)
        If m_connected Then m_bcpController.RegisterDisplay name, width, height, id, dmdstyle
    End Sub

    Public Sub Send(commandMessage)
        If m_connected Then m_bcpController.Send commandMessage
    End Sub

    Public Sub Reset()
        If m_connected Then m_bcpController.Reset
    End Sub

    Public Sub PlaySlide(slide, context, calling_context, action, expire, priorty, kwargs)
        If m_connected Then m_bcpController.PlaySlide slide, Replace(context, "mode_", ""), calling_context, action, expire, priorty, kwargs
    End Sub

    Public Sub RemoveSlide(slide)
        If m_connected Then m_bcpController.RemoveSlide slide
    End Sub

    Public Sub PlaySound(sound, context, calling_context, priorty)
        If m_connected Then m_bcpController.PlaySound sound, Replace(context, "mode_", ""), calling_context, priorty
    End Sub

    Public Sub StopSound(sound)
        If m_connected Then m_bcpController.StopSound sound
    End Sub

    Public Sub PlayWidget(widget, context, calling_context, priorty, expire)
        If m_connected Then m_bcpController.PlayWidget widget, Replace(context, "mode_", ""), calling_context, priorty, expire
    End Sub

    Public Sub SlidesClear(context)
        If m_connected Then m_bcpController.SlidesClear Replace(context, "mode_", "")
    End Sub

    Public Sub ModeStart(name, priority)
        If m_connected Then m_bcpController.ModeStart name, priority
    End Sub

    Public Sub ModeStop(name)
        If m_connected Then m_bcpController.ModeStopWithContext name, Replace(name, "mode_", "")
    End Sub

    Public Sub SendPlayerVariable(name, value, prevValue)
        If m_connected Then m_bcpController.SendPlayerVariable name, value, prevValue, Getglf_currentPlayerNumber() + 1
    End Sub

    Public Sub SendMachineVariable(name, value, prevValue)
        If m_connected Then m_bcpController.SendMachineVariable name, value, prevValue
    End Sub

    Public Function GetMessages()
        If m_connected Then GetMessages = m_bcpController.GetMessages()
    End Function

    Public Sub ModeList()
        If m_connected Then m_bcpController.ModeList "[" & glf_running_modes & "]"
    End Sub

    Public Sub Disconnect()
        If m_connected Then
            m_bcpController.Disconnect()
            m_connected = False
            useBcp = False
        End If
    End Sub
End Class

Sub Glf_BcpSendPlayerVar(args)
    If useBcp=False Then
        Exit Sub
    End If
    Dim ownProps, kwargs : ownProps = args(0) : kwargs = args(1) 
    Dim player_var : player_var = kwargs(0)
    Dim value : value = kwargs(1)
    Dim prevValue : prevValue = kwargs(2)
    bcpController.SendPlayerVariable player_var, value, prevValue
End Sub

Sub Glf_BcpSendMachineVar(key, value, prevValue)
    If useBcp=False Then
        Exit Sub
    End If
    bcpController.SendMachineVariable key, value, prevValue
End Sub

Sub Glf_BcpSendEvent(evt, kwargs)
    If useBcp=False Then Exit Sub
    bcpController.Send VpxBcpEventMessage(evt, kwargs)
End Sub

Sub Glf_BcpAddPlayer(playerNum)
    If useBcp Then
        bcpController.Send("player_added?player_num=int:"&playerNum)
        dim p
        Select Case playerNum
            Case 1:
                p = "PLAYER 1"
            Case 2:
                p = "PLAYER 2"
            Case 3:
                p = "PLAYER 3"
            Case 4:
                p = "PLAYER 4"
        End Select
        Dim key, player_state
        Set player_state = glf_playerState(p)
        For Each key in player_state.Keys()
            Glf_BcpSendPlayerVar Array(Null, Array(key, player_state(key), Empty))
        Next
    End If
End Sub

Sub Glf_BcpUpdate()
    If useBcp=False Then
        Exit Sub
    End If
    Dim messages : messages = bcpController.GetMessages()
    If IsEmpty(messages) Then
        Exit Sub
    End If
    If IsArray(messages) and UBound(messages)>-1 Then
        Dim message, parameters, parameter, eventName
        For Each message in messages
            glf_debugLog.WriteToLog "BCP Update", message.GetValue("RawMessage")
            Select Case message.Command
                case "hello"
                    bcpController.Reset
                case "monitor_start"
                    Dim category : category = message.GetValue("category")
                    If category = "player_vars" Then
                        glf_monitor_player_vars = True
                        'AddPlayerStateEventListener "score", "bcp_player_var_score_0", 0, "Glf_BcpSendPlayerVar", 1000, Null
                        'AddPlayerStateEventListener "current_ball", "bcp_player_var_ball_0", 0, "Glf_BcpSendPlayerVar", 1000, Null
                    End If
                    If category = "machine_vars" Then
                        Dim key
                        For Each key In glf_machine_vars.Keys
                            Glf_BcpSendMachineVar key, glf_machine_vars(key).Value, Null
                        Next
                    End If
                case "register_trigger"
                    eventName = message.GetValue("event")
                    glf_debugLog.WriteToLog "BCP Update: Register Trigger", eventName
                case "trigger"
                    eventName = message.GetValue("name")
                    glf_debugLog.WriteToLog "BCP Update: Trigger", eventName
                    DispatchPinEvent eventName, Null
            End Select
        Next
    End If
    bcpController.ModeList()
End Sub

Function GlfVpxBcpControllerEventHandler(args)
    
    Dim ownProps, kwargs : ownProps = args(0)
    If IsObject(args(1)) Then
        Set kwargs = args(1) 
    Else
        kwargs = args(1)
    End If
    Dim evt : evt = ownProps(0)
    Select Case evt
        Case "player_added"
            bcpController.Send "player_added?player_num=int:" & kwargs("num")
        Case "next_player"
            Dim p_num : p_num = Getglf_currentPlayerNumber() + 1
            bcpController.Send "player_turn_start?player_num=int:" & p_num
            bcpController.Send "ball_start?player_num=int:" & p_num & "&ball=int:" & GetPlayerState("ball")
            bcpController.SendPlayerVariable "number", p_num, p_num-1
            'bcpController.SendPlayerVariable "number", 1, 0
        Case "ball_end"
            bcpController.Send "ball_end"
    End Select
    If IsObject(args(1)) Then
        Set GlfVpxBcpControllerEventHandler = kwargs
    Else
        GlfVpxBcpControllerEventHandler = kwargs
    End If
    
End Function


' Preserve the public helper for existing table scripts.
Function BcpDrainMessages(controller)
    BcpDrainMessages = VpxBcpDrainMessages(controller)
End Function
