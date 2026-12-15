Attribute VB_Name = "modSearch"
Option Explicit

' SCM 챗봇 실행
Public Sub OpenSCMChat()

    If Not EnsureSCMCache Then Exit Sub

    frmSCMChat.Show vbModeless
    frmSCMChat.PositionChatBot

End Sub

