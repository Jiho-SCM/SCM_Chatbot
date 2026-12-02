
Option Explicit

Private Sub Workbook_Open()

    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean

    Dim errNumber As Long
    Dim errDescription As String

    On Error GoTo ErrorHandler

    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' 시작 시 입고 일정 시트 활성화
    ThisWorkbook.Worksheets("입고 일정").Activate

    Application.EnableEvents = oldEnableEvents
    
    Application.Calculate

    ' SCM 데이터 캐시 생성
    BuildSCMCache False

    ' 챗봇 실행
    frmSCMChat.Show vbModeless

    frmSCMChat.PositionChatBot

SafeExit:

    Application.ScreenUpdating = oldScreenUpdating
    Application.EnableEvents = oldEnableEvents

    If errNumber <> 0 Then

        MsgBox "SCM 챗봇 자동 실행 중 오류가 발생했습니다." & _
               vbCrLf & _
               "오류 번호: " & errNumber & vbCrLf & _
               "오류 내용: " & errDescription, _
               vbExclamation, "SCM 챗봇"

    End If

    Exit Sub

ErrorHandler:

    errNumber = Err.Number
    errDescription = Err.Description

    Resume SafeExit

End Sub


Private Sub Workbook_SheetActivate(ByVal Sh As Object)

    On Error GoTo ExitHandler

    If Sh.Name = "입고 일정" Then

        If Not frmSCMChat.Visible Then
            frmSCMChat.Show vbModeless
        End If

        frmSCMChat.PositionChatBot

    Else

        If frmSCMChat.Visible Then
            frmSCMChat.Hide
        End If

    End If

ExitHandler:

End Sub






