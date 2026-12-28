VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsChatInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents Txt As MSForms.textBox
Attribute Txt.VB_VarHelpID = -1
Private WithEvents Suggestions As MSForms.listBox
Attribute Suggestions.VB_VarHelpID = -1


Public Sub Initialize( _
    ByVal inputControl As MSForms.textBox, _
    ByVal listControl As MSForms.listBox)

    Set Txt = inputControl
    Set Suggestions = listControl

End Sub


Private Sub Txt_Change()

    If Suggestions Is Nothing Then Exit Sub

    frmSCMChat.UpdateChatSuggestions Txt.Text

End Sub


Private Sub Suggestions_MouseUp( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal X As Single, _
    ByVal Y As Single)

    If Suggestions.ListIndex >= 0 Then
        frmSCMChat.SelectChatSuggestion Suggestions.Value
    End If

End Sub


Private Sub Txt_KeyDown( _
    ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)

    Dim listShown As Boolean

    listShown = (Suggestions.Visible And Suggestions.ListCount > 0)

    Select Case KeyCode

        Case vbKeyReturn

            If listShown Then
                ' 모델코드를 치는 중이면 첫 번째 후보 자동 선택 (기존 방식)
                ' 한글 질문은 고른 후보가 없으면 입력한 문장 그대로 보냄
                If Suggestions.ListIndex < 0 And Not HasHangul(txt.Text) Then Suggestions.ListIndex = 0
                If Suggestions.ListIndex >= 0 Then frmSCMChat.SelectChatSuggestion Suggestions.Value
            End If

            ' Enter 한 번으로 조회
            KeyCode = 0
            frmSCMChat.HandleButton "btnSend"

        Case vbKeyDown

            If listShown Then
                If Suggestions.ListIndex < Suggestions.ListCount - 1 Then
                    Suggestions.ListIndex = Suggestions.ListIndex + 1
                End If
                KeyCode = 0
            End If

        Case vbKeyUp

            If listShown Then
                If Suggestions.ListIndex > 0 Then
                    Suggestions.ListIndex = Suggestions.ListIndex - 1
                End If
                KeyCode = 0
            End If

        Case vbKeyEscape

            Suggestions.Visible = False
            Suggestions.ListIndex = -1
            KeyCode = 0

    End Select

End Sub


