' Standalone BCP example: no GLF include or GLF globals.
' Install the COM transport and add a VPX Timer named BcpTimer.
' Start a media controller on port 5050 with a slide named base.
' Merge these handlers with your existing table hooks if necessary.
ExecuteGlobal GetTextFile("vpx-bcp.vbs")

Dim media, mediaScore, monitorScore
mediaScore = 0
monitorScore = False

Sub Table1_Init()
    Set media = CreateVpxBcpController()
    media.Connect 5050, "", True, "", ""
    BcpTimer.Interval = 300
    BcpTimer.Enabled = True
End Sub

Sub BcpTimer_Timer()
    Dim messages, message
    messages = media.GetMessages()
    If IsArray(messages) Then
        For Each message In messages
            Select Case message.Command
                Case "hello"
                    media.Reset
                    media.Send "player_added?player_num=int:1"
                    media.SendPlayerVariable "score", mediaScore, Empty, 1
                    media.PlaySlide "base", "base", "", "play", 0, 100, Null
                Case "monitor_start"
                    If message.GetValue("category") = "player_vars" Then
                        monitorScore = True
                        media.SendPlayerVariable "score", mediaScore, Empty, 1
                    End If
                Case "trigger"
                    HandleMediaEvent message.GetValue("name")
            End Select
        Next
    End If
End Sub

Sub AwardPoints(points)
    Dim previous: previous = mediaScore
    mediaScore = mediaScore + points
    If monitorScore Then media.SendPlayerVariable "score", mediaScore, previous, 1
End Sub

Sub HandleMediaEvent(name)
    ' Connect incoming media events to your table rules here.
End Sub

Sub Table1_Exit()
    BcpTimer.Enabled = False
    If IsObject(media) Then media.Disconnect
End Sub
