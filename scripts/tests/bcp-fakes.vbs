' Transport boundary doubles shared by standalone and GLF integration tests.
Class RecordingTransport
    Public Messages, Incoming, Connection, Logging, Displays, Disconnects, FailConnect, FailRead, FailLogging, FailDisconnect, FailDisplay, DisplayArguments, ReadCalls
    Private m_next
    Private Sub Class_Initialize()
        Set Messages = CreateObject("Scripting.Dictionary")
        Set Incoming = CreateObject("Scripting.Dictionary")
        Logging = False: Disconnects = 0: Displays = 0: m_next = 0
        ReadCalls = 0
        FailConnect = False: FailRead = False
    End Sub
    Public Sub EnableLogging()
        Logging = True
        If FailLogging Then Err.Raise 903, "RecordingTransport", "Logging failed"
    End Sub
    Public Sub Connect(port, godotPath, projectPath)
        CheckConnect
        Connection = "project|" & port & "|" & godotPath & "|" & projectPath
    End Sub
    Public Sub ConnectToDebug(port)
        CheckConnect
        Connection = "debug|" & port
    End Sub
    Public Sub ConnectToBuild(port, command)
        CheckConnect
        Connection = "build|" & port & "|" & command
    End Sub
    Private Sub CheckConnect()
        If FailConnect Then Err.Raise 901, "RecordingTransport", "Connection refused"
    End Sub
    Public Sub RegisterDisplay(name, width, height, id, style)
        If FailDisplay Then Err.Raise 905, "RecordingTransport", "Display failed"
        Displays = Displays + 1
        DisplayArguments = name & "|" & width & "|" & height & "|" & id & "|" & style
    End Sub
    Public Sub Send(message): Messages.Add Messages.Count, message: End Sub
    Public Function ReadMessage()
        ReadCalls = ReadCalls + 1
        If FailRead Then Err.Raise 902, "RecordingTransport", "Read failed"
        Set ReadMessage = Nothing
        If m_next < Incoming.Count Then
            Set ReadMessage = Incoming(m_next)
            m_next = m_next + 1
        End If
    End Function
    Public Sub Disconnect()
        Disconnects = Disconnects + 1
        If FailDisconnect Then Err.Raise 904, "RecordingTransport", "Disconnect failed"
    End Sub
End Class

Class LegacyTransport
    Public Calls, Messages, Incoming, EmptyQueue
    Private Sub Class_Initialize()
        Calls = 0
        Set Messages = CreateObject("Scripting.Dictionary")
        Set Incoming = CreateObject("Scripting.Dictionary")
        EmptyQueue = False
    End Sub
    Public Sub EnableLogging(): End Sub
    Public Sub ConnectToDebug(port): End Sub
    Public Sub Send(message): Messages.Add Messages.Count, message: End Sub
    Public Function GetMessages()
        Calls = Calls + 1
        If Not EmptyQueue Then GetMessages = Incoming.Items
    End Function
    Public Sub Disconnect(): End Sub
End Class

Class BcpTestMessage
    Public Command, Values
    Private Sub Class_Initialize(): Set Values = CreateObject("Scripting.Dictionary"): End Sub
    Public Function GetValue(name)
        GetValue = ""
        If Values.Exists(name) Then GetValue = Values(name)
    End Function
End Class
