' VPX BCP script API v1, compatibility release 1.0.0.
' Standalone client extracted from GLF at 4f7719f; no GLF runtime required.
' Message serialization and cache behavior intentionally match that baseline.

Function CreateVpxBcpController()
    Set CreateVpxBcpController = New VpxBcpController
End Function

Class VpxBcpController
    Private m_bcpController, m_connected, m_mode_list

    Private Sub Class_Initialize()
        Set m_bcpController = Nothing
        m_connected = False
        m_mode_list = "[]"
    End Sub

    Public Property Get ApiVersion(): ApiVersion = 1: End Property
    Public Property Get Connected(): Connected = m_connected: End Property

    Public Property Set Transport(controller)
        If m_connected Then Err.Raise 5, "VpxBcpController", "Disconnect before replacing the transport."
        Set m_bcpController = controller
    End Property

    Public Sub Connect(port, backboxCommand, debug, godotPath, projectPath)
        Dim errorNumber, errorSource, errorDescription
        On Error Resume Next
        If m_bcpController Is Nothing Then Set m_bcpController = CreateObject("vpx_bcp_controller.VpxBcpController")
        If backboxCommand = "" Then m_bcpController.EnableLogging()
        If backboxCommand = "" And debug = False Then
            m_bcpController.Connect port, godotPath, projectPath
        ElseIf backboxCommand = "" Then
            m_bcpController.ConnectToDebug port
        Else
            m_bcpController.ConnectToBuild port, backboxCommand
        End If
        m_connected = True
        m_mode_list = "[]"
        errorNumber = Err.Number
        errorSource = Err.Source
        errorDescription = Err.Description
        On Error GoTo 0
        If errorNumber <> 0 Then
            m_connected = False
            Err.Raise errorNumber, errorSource, errorDescription
        End If
    End Sub

    Public Sub RegisterDisplay(name, width, height, id, dmdstyle)
        If m_connected Then
            m_bcpController.RegisterDisplay name, width, height, id, dmdstyle
        End If
    End Sub

	Public Sub Send(commandMessage)
		If m_connected = True Then
            m_bcpController.Send commandMessage
        End If
	End Sub

    Public Function GetMessages
		If m_connected Then
            GetMessages = VpxBcpDrainMessages(m_bcpController)
        End If
	End Function

    Public Sub Reset()
		If m_connected Then
            m_bcpController.Send "reset"
            m_bcpController.Send "trigger?name=windowtitle"
        End If
	End Sub

    Public Sub PlaySlide(slide, context, calling_context, action, expire, priorty, kwargs)
		If m_connected Then
            Dim kwargsString : kwargsString = ""
            Dim key
            If Not IsNull(kwargs) Then
                For Each key In kwargs.Keys
                    Dim value : value = kwargs(key)
                    Select Case VarType(value)
                        Case vbInteger, vbLong
                            value = value
                        Case vbSingle, vbDouble
                            value = value
                        Case vbString
                            value = """" & value & """"
                        Case vbBoolean
                            value = CStr(value)
                        Case Else
                            value = ""
                    End Select
                    kwargsString = kwargsString & " ," & """" & key & """: " & value
                Next
            End If
            m_bcpController.Send "trigger?json={""name"": ""slides_play"", ""settings"": {""" & slide & """: {""action"": """ & action & """, ""expire"": " & expire & "}}, ""context"": """ & context & """, ""calling_context"": """ & calling_context & """, ""priority"": " & priorty & kwargsString &"}"
        End If
	End Sub

    Public Sub RemoveSlide(slide)
		If m_connected Then
            m_bcpController.Send "trigger?json={""name"": ""slides_play"", ""settings"": {""" & slide & """: {""action"": ""remove""}}}"
        End If
	End Sub

    Public Sub PlaySound(sound, context, calling_context, priorty)
		If m_connected Then
            m_bcpController.Send "trigger?json={""name"": ""sounds_play"", ""settings"": {""" & sound & """: {""action"": ""play"", ""expire"": 0}}, ""context"": """ & context & """, ""calling_context"": """ & calling_context & """, ""priority"": " & priorty & "}"
        End If
	End Sub

    Public Sub StopSound(sound)
		If m_connected Then
            m_bcpController.Send "trigger?json={""name"": ""sounds_play"", ""settings"": {""" & sound & """: {""action"": ""stop""}}}"
        End If
	End Sub

    Public Sub PlayWidget(widget, context, calling_context, priorty, expire)
		If m_connected Then
            If IsEmpty(expire) Then
                m_bcpController.Send "trigger?json={""name"": ""widgets_play"", ""settings"": {""" & widget & """: {""action"": ""play"", ""expire"": null, ""x"": 0, ""y"": 0}}, ""context"": """ & context & """, ""calling_context"": """ & calling_context & """, ""priority"": " & priorty & "}"
            Else
                m_bcpController.Send "trigger?json={""name"": ""widgets_play"", ""settings"": {""" & widget & """: {""action"": ""play"", ""expire"": " & expire & " , ""x"": 0, ""y"": 0}}, ""context"": """ & context & """, ""calling_context"": """ & calling_context & """, ""priority"": " & priorty & "}"
            End If
        End If
	End Sub

    Public Sub ModeList(runningModes)
        If m_connected Then
            If m_mode_list <> runningModes Then
                m_bcpController.Send "mode_list?json={""running_modes"": " & runningModes & "}"
                m_mode_list = runningModes
            End If
        End If
    End Sub

    Public Sub SlidesClear(context)
        If m_connected Then
            m_bcpController.Send "trigger?name=slides_clear&context=" & context
        End If
    End Sub

    Public Sub ModeStart(name, priority)
        If m_connected Then
            m_bcpController.Send "mode_start?priority=int:" & priority & "&name=" & name
        End If
    End Sub

    Public Sub ModeStop(name)
        ModeStopWithContext name, name
    End Sub

    Public Sub ModeStopWithContext(name, context)
        If m_connected Then
            SlidesClear context
            m_bcpController.Send "mode_stop?name=" & name
        End If
    End Sub


    Public Sub SendPlayerVariable(name, value, prevValue, playerNum)
		If m_connected Then
            m_bcpController.Send "player_variable?name=" & name & "&value=" & EncodeVariable(value) & "&prev_value=" & EncodeVariable(prevValue) & "&change=" & EncodeVariable(VariableVariance(value, prevValue)) & "&player_num=int:" & playerNum
        End If
	End Sub

    Public Sub SendMachineVariable(name, value, prevValue)
		If m_connected Then
            m_bcpController.Send "machine_variable?name=" & name & "&value=" & EncodeVariable(value) & "&prev_value=" & EncodeVariable(prevValue) & "&change=" & EncodeVariable(VariableVariance(value, prevValue))
        End If
	End Sub

    Private Function EncodeVariable(value)
        Dim retValue
        Select Case VarType(value)
            Case vbInteger, vbLong
                retValue = "int:" & value
            Case vbSingle, vbDouble
                retValue = "float:" & value
            Case vbString
                retValue = value
            Case vbBoolean
                retValue = "bool:" & CStr(value)
            Case Else
                retValue = "NoneType:"
        End Select
        EncodeVariable = retValue
    End Function

    Private Function VariableVariance(v1, v2)
        Dim retValue
        Select Case VarType(v1)
            Case vbInteger, vbLong, vbSingle, vbDouble
                retValue = Abs(v1 - v2)
            Case Else
                retValue = True
        End Select
        VariableVariance = retValue
    End Function

    Public Sub Disconnect()
        If m_connected Then
            m_bcpController.Disconnect()
            m_connected = False
        End If
    End Sub

    Public Sub SendEvent(evt, kwargs)
        Send VpxBcpEventMessage(evt, kwargs)
    End Sub
End Class

' Pure formatting helper also used by hosts with their own Send implementation.
Function VpxBcpEventMessage(evt, kwargs)
    Dim kwargsString : kwargsString = ""
    If Not IsNull(kwargs) Then
        Dim key
        For Each key In kwargs.Keys
            Dim value : value = kwargs(key)
            Select Case VarType(value)
                Case vbInteger, vbLong
                    value = "int:" & value
                Case vbSingle, vbDouble
                    value = "float:" & value
                Case vbString
                    value = value
                Case vbBoolean
                    value = "bool:" & CStr(value)
                Case Else
                    value = "NoneType:"
            End Select
            kwargsString = kwargsString & "&" & key & "=" & value
        Next
    End If

    VpxBcpEventMessage = "trigger?name=" & evt & kwargsString
End Function

' Namespaced to coexist with the historical GLF helper.
Function VpxBcpDrainMessages(controller)
    Dim result(), count, message
    Dim errorNumber, errorSource, errorDescription

    ' Probe by reading once; retain that first message if the native API exists.
    ' Only a missing member permits fallback. Other failures must reach the caller.
    On Error Resume Next
    Err.Clear
    Set message = controller.ReadMessage()
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    On Error GoTo 0

    Select Case errorNumber
        Case 438, -2147352570, -2147352573 ' Unsupported member / unknown name / member not found
            VpxBcpDrainMessages = controller.GetMessages()
            Exit Function
        Case 0
            ' Native controller: continue draining below.
        Case Else
            Err.Raise errorNumber, errorSource, errorDescription
    End Select

    count = 0
    Do
        If message Is Nothing Then Exit Do
        ReDim Preserve result(count)
        Set result(count) = message
        count = count + 1
        Set message = controller.ReadMessage()
    Loop
    If count = 0 Then
        VpxBcpDrainMessages = Array()
    Else
        VpxBcpDrainMessages = result
    End If
End Function

