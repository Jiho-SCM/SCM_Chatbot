VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSCMChat 
   Caption         =   "SCM 물류 챗봇"
   ClientHeight    =   2020
   ClientLeft      =   -10
   ClientTop       =   0
   ClientWidth     =   1350
   OleObjectBlob   =   "frmSCMChat.frx":0000
   StartUpPosition =   2  '화면 가운데
End
Attribute VB_Name = "frmSCMChat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =========================================================
' 0. 전역 변수 및 상수
' =========================================================
Private mInputHandler As clsChatInput
Private mButtonHandlers As Collection

Private mHistory As Object          ' 대화 출력 영역
Private mInput As Object            ' 입력창
Private mList As Object             ' 자동완성 목록

Private mUpdatingSuggestions As Boolean
Private mResizing As Boolean
Private mFormReady As Boolean

Private mLabelCount As Long
Private mContentHeight As Single

Private Const MIN_CHAT_WIDTH As Single = 350
Private Const MIN_CHAT_HEIGHT As Single = 450
Private Const CHAT_LINE_HEIGHT As Single = 18
Private Const CHAT_LINE_GAP As Single = 8

Private Const CLR_BLUE As Long = 10181156   ' RGB(36, 90, 155)
Private Const CLR_DARK As Long = 2960685    ' RGB(45, 45, 45)
Private Const CLR_GRAY As Long = 9539985    ' RGB(145, 145, 145)
Private Const CLR_RED As Long = 220         ' RGB(220, 0, 0)

Private Const DAY_NAMES As String = "일월화수목금토"

' =========================================================
' 1. 폼 이벤트
' =========================================================
Private Sub UserForm_Initialize()

    BuildChatInterface
    InitializeChatAutocomplete

    Me.StartUpPosition = 0
    mFormReady = True

    PositionChatBot

End Sub

Private Sub UserForm_Activate()

    PositionChatBot
    EnableUserFormResize Me.Caption

End Sub

Private Sub UserForm_Terminate()

    mFormReady = False

    Set mInputHandler = Nothing
    Set mButtonHandlers = Nothing

End Sub

Public Sub PositionChatBot()

    MoveChatBotToBottomRight Me.Caption

End Sub

' =========================================================
' 2. 채팅 화면 구성
' =========================================================
Private Sub BuildChatInterface()

    Set mButtonHandlers = New Collection
    mContentHeight = 8

    Me.Caption = "SCM 물류 챗봇"
    Me.Width = 430
    Me.Height = 650
    Me.BackColor = RGB(248, 249, 251)

    ' 상단 헤더
    With Me.Controls.Add("Forms.Label.1", "lblHeader")
        .Left = 0
        .Top = 0
        .Width = Me.InsideWidth
        .Height = 48
        .Caption = "  SCM 물류 챗봇"
        .BackColor = CLR_BLUE
        .ForeColor = RGB(255, 255, 255)
        .Font.Name = "맑은 고딕"
        .Font.Size = 14
        .Font.Bold = True
        .TextAlign = 1
    End With

    ' 대화 출력 영역
    Set mHistory = Me.Controls.Add("Forms.Frame.1", "fraChatHistory")

    With mHistory
        .Left = 12
        .Top = 60
        .Width = Me.InsideWidth - 56
        .Height = 450
        .Caption = ""
        .BackColor = RGB(255, 255, 255)
        .BorderStyle = 0
        .ScrollBars = 2
        .ScrollHeight = 450
        .KeepScrollBarsVisible = 2
    End With

    AddChatButton "btnReset", "새 대화", 12, 520, 90, 32

    ' 입력창
    Set mInput = Me.Controls.Add("Forms.TextBox.1", "txtMessage")

    With mInput
        .Left = 12
        .Top = 565
        .Width = 310
        .Height = 32
        .Font.Name = "맑은 고딕"
        .Font.Size = 10
        .SpecialEffect = 2
    End With

    AddChatButton "btnSend", "전송", 330, 565, 56, 32

    ShowGreeting

End Sub

Private Sub AddChatButton( _
    ByVal controlName As String, _
    ByVal buttonText As String, _
    ByVal X As Single, _
    ByVal Y As Single, _
    ByVal w As Single, _
    ByVal h As Single)

    Dim Btn As MSForms.CommandButton
    Dim handler As clsChatButton

    Set Btn = Me.Controls.Add("Forms.CommandButton.1", controlName)

    With Btn
        .Left = X
        .Top = Y
        .Width = w
        .Height = h
        .Caption = buttonText
        .Font.Name = "맑은 고딕"
        .Font.Size = 9
        .BackColor = RGB(220, 235, 250)
        .ForeColor = RGB(35, 75, 115)
    End With

    Set handler = New clsChatButton
    Set handler.Btn = Btn
    mButtonHandlers.Add handler

End Sub

Private Sub ShowGreeting()

    AppendChat "안녕하세요! SCM 물류 챗봇입니다."
    AppendChat "조회할 모델명을 입력 후 Enter 키를 눌러주세요."
    AppendChat "앞 글자만 입력하시면 자동 목록이 나타납니다."

End Sub

' =========================================================
' 3. 버튼 및 사용자 입력 처리
' =========================================================
Public Sub HandleButton(ByVal buttonName As String)

    Select Case buttonName
        Case "btnSend": ProcessUserMessage
        Case "btnReset": ResetChatHistory
    End Select

End Sub

Private Sub ResetChatHistory()

    Dim i As Long

    For i = mHistory.Controls.Count - 1 To 0 Step -1
        mHistory.Controls.Remove mHistory.Controls(i).Name
    Next i

    mContentHeight = 8
    mLabelCount = 0

    mHistory.ScrollTop = 0
    mHistory.ScrollHeight = mHistory.InsideHeight

    ClearInput
    ShowGreeting
    mInput.SetFocus

End Sub

Private Sub ClearInput()

    mUpdatingSuggestions = True

    mInput.Value = ""
    mList.Clear
    mList.Visible = False

    mUpdatingSuggestions = False

End Sub

Private Sub ProcessUserMessage()

    Dim userMessage As String

    userMessage = Trim$(CStr(mInput.Value))

    If userMessage = "" Then Exit Sub

    AddChatBlock "나: " & userMessage, CLR_BLUE, True
    ClearInput

    If Not EnsureSCMCache Then
        AppendChat "SCM 데이터를 불러오지 못했습니다."
    ElseIf Not ModelExistsInCache(userMessage) Then
        AppendChat "검색 결과가 없습니다. 모델명을 다시 확인해 주세요."
    Else
        AppendChat "모델명을 확인했습니다: " & userMessage
        AppendChat "입고 일정을 조회합니다."
        ShowInboundResults userMessage
    End If

End Sub

' =========================================================
' 4. 메시지 출력
' =========================================================
Private Sub AppendChat(ByVal message As String)

    AddChatBlock message, CLR_DARK, False

End Sub

Private Sub AddChatBlock( _
    ByVal message As String, _
    ByVal fontColor As Long, _
    ByVal isBold As Boolean, _
    Optional ByVal isCompletedPO As Boolean = False, _
    Optional ByVal updateScroll As Boolean = True)

    Dim lineItem As Variant
    Dim lineText As String
    Dim trimmedLine As String
    Dim separatorPos As Long

    For Each lineItem In Split(message, vbCrLf)

        lineText = CStr(lineItem)
        trimmedLine = Trim$(lineText)
        separatorPos = InStr(1, lineText, " : ")

        Select Case True

            Case lineText = ""
                mContentHeight = mContentHeight + CHAT_LINE_GAP

            Case isCompletedPO
                ' 입고완료 PO는 전체 회색
                AddChatLine lineText, CLR_GRAY, False

            Case trimmedLine = "미정", Left$(trimmedLine, 2) = "-."
                ' 단독 미정, 센터별 이송 내역은 빨간색
                AddChatLine lineText, CLR_RED, isBold

            Case Left$(trimmedLine, 1) = "■" And separatorPos > 0
                ' 항목명은 기본색, 값은 빨간색
                AddChatLineParts Left$(lineText, separatorPos + 1), _
                                 Mid$(lineText, separatorPos + 3), _
                                 fontColor, isBold

            Case Else
                AddChatLine lineText, fontColor, isBold

        End Select

    Next lineItem

    If updateScroll Then UpdateChatScroll

End Sub

Private Sub AddChatLine( _
    ByVal message As String, _
    ByVal fontColor As Long, _
    ByVal isBold As Boolean)

    NewChatLabel message, 8, fontColor, isBold, False

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT

End Sub

Private Sub AddChatLineParts( _
    ByVal labelText As String, _
    ByVal valueText As String, _
    ByVal labelColor As Long, _
    ByVal isBold As Boolean)

    Dim lbl As MSForms.Label

    Set lbl = NewChatLabel(labelText, 8, labelColor, isBold, True)

    NewChatLabel valueText, lbl.Left + lbl.Width, CLR_RED, isBold, True

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT

End Sub

Private Function NewChatLabel( _
    ByVal captionText As String, _
    ByVal leftPos As Single, _
    ByVal fontColor As Long, _
    ByVal isBold As Boolean, _
    ByVal fitText As Boolean) As MSForms.Label

    Dim lbl As MSForms.Label

    mLabelCount = mLabelCount + 1

    Set lbl = mHistory.Controls.Add("Forms.Label.1", "lblChat" & mLabelCount)

    With lbl
        .Left = leftPos
        .Top = mContentHeight
        If Not fitText Then .Width = mHistory.InsideWidth - 16
        .Height = CHAT_LINE_HEIGHT
        .Caption = captionText
        .WordWrap = False
        .AutoSize = fitText
        .BackStyle = 0
        .ForeColor = fontColor
        .Font.Name = "맑은 고딕"
        .Font.Size = 10
        .Font.Bold = isBold
    End With

    Set NewChatLabel = lbl

End Function

Private Sub UpdateChatScroll()

    Dim maxScroll As Single

    On Error GoTo ExitHandler

    mHistory.ScrollHeight = mContentHeight + 15

    maxScroll = mHistory.ScrollHeight - mHistory.InsideHeight
    If maxScroll < 0 Then maxScroll = 0

    mHistory.ScrollTop = maxScroll

ExitHandler:

End Sub

' =========================================================
' 5. 입고 일정 조회
' =========================================================
Private Sub ShowInboundResults(ByVal modelName As String)

    Dim rowList As Collection
    Dim sortedRows() As Long

    Dim i As Long
    Dim stage As Long
    Dim col As Long
    Dim dataRow As Long

    Dim salesPlan As String
    Dim poNo As String
    Dim status As String
    Dim resultText As String

    Dim cardColor As Long
    Dim isCompletedPO As Boolean

    On Error GoTo ErrorHandler

    Set rowList = GetModelRowsFromCache(modelName)

    If rowList.Count = 0 Then
        AppendChat "검색 결과가 없습니다. 물류관리팀에 문의 바랍니다."
        Exit Sub
    End If

    sortedRows = SortRowsByPlanMonth(rowList)

    AppendChat "모델명: " & modelName
    AppendChat "총 " & rowList.Count & "건의 PO 입고 일정"

    For i = 1 To rowList.Count

        dataRow = sortedRows(i)

        salesPlan = ChatText(gInboundData(dataRow, 5))
        poNo = ChatText(gInboundData(dataRow, 3))
        status = ChatText(gInboundData(dataRow, 8))

        If salesPlan = "미정" Then salesPlan = "매출계획 미정"
        If status = "미정" Or status = "상태 미정" Then status = ""

        isCompletedPO = (status = "입고완료")

        ' 상태 미정 PO는 파란색 굵게 (입고완료는 AddChatBlock에서 회색 처리)
        If status = "" Then cardColor = CLR_BLUE Else cardColor = CLR_DARK

        resultText = _
            "--------------------------------" & vbCrLf & _
            "[" & salesPlan & "]" & vbCrLf & _
            "PO: " & poNo & " / PO수량: " & _
            ChatQuantityText(gInboundData(dataRow, 7)) & vbCrLf & _
            "입고 상태: " & status & vbCrLf & vbCrLf

        ' 1차 입고 (I:K열)
        AddInboundStageText resultText, 1, dataRow, poNo, modelName

        ' 1차 입항예정일이 있을 때만 2차(L:N), 3차(O:Q) 표시
        If HasArrivalDate(gInboundData(dataRow, 10)) Then

            For stage = 2 To 3

                col = 9 + (stage - 1) * 3

                If SafeCacheNumber(gInboundData(dataRow, col)) > 0 Then
                    If HasArrivalDate(gInboundData(dataRow, col + 1)) Then
                        AddInboundStageText resultText, stage, dataRow, poNo, modelName
                    End If
                End If

            Next stage

        End If

        AddChatBlock resultText, cardColor, (status = ""), isCompletedPO, False

        mContentHeight = mContentHeight + CHAT_LINE_GAP

    Next i

    AppendChat "총 " & rowList.Count & "건 조회 완료."

    Exit Sub

ErrorHandler:

    AppendChat "입고 일정 조회 중 오류가 발생했습니다: " & Err.Description

End Sub

' 매출계획 월 오름차순 정렬 (같은 월은 원래 순서 유지)
Private Function SortRowsByPlanMonth(ByVal rowList As Collection) As Long()

    Dim rowsArr() As Long
    Dim months() As Long

    Dim i As Long
    Dim j As Long
    Dim currentRow As Long
    Dim currentMonth As Long

    ReDim rowsArr(1 To rowList.Count)
    ReDim months(1 To rowList.Count)

    For i = 1 To rowList.Count

        currentRow = CLng(rowList(i))
        currentMonth = SalesPlanMonth(ChatText(gInboundData(currentRow, 5)))

        j = i - 1

        Do While j >= 1

            If months(j) <= currentMonth Then Exit Do

            rowsArr(j + 1) = rowsArr(j)
            months(j + 1) = months(j)
            j = j - 1

        Loop

        rowsArr(j + 1) = currentRow
        months(j + 1) = currentMonth

    Next i

    SortRowsByPlanMonth = rowsArr

End Function

Private Sub AddInboundStageText( _
    ByRef resultText As String, _
    ByVal stage As Long, _
    ByVal dataRow As Long, _
    ByVal poNo As String, _
    ByVal modelName As String)

    Dim col As Long

    col = 9 + (stage - 1) * 3       ' 수량 열 (다음 열: 입항일, 입고일)

    resultText = resultText & _
        "  [" & stage & "차 입고]" & vbCrLf & _
        "  ■ 선적 수량 : " & ChatQuantityText(gInboundData(dataRow, col)) & vbCrLf & _
        "  ■ 입항 예정일 : " & InboundDateLabel(gInboundData(dataRow, col + 1)) & vbCrLf & _
        "  ■ 물류 입고일" & vbCrLf

    AppendStageTransferText resultText, poNo, modelName, dataRow, stage

    resultText = resultText & vbCrLf

End Sub

' =========================================================
' PO + 모델명 기준 입고 차수별 이송 내역 집계
' =========================================================
Private Sub AppendStageTransferText( _
    ByRef resultText As String, _
    ByVal poNo As String, _
    ByVal modelName As String, _
    ByVal dataRow As Long, _
    ByVal stage As Long)

    Dim dict As Object
    Dim transferRows As Collection

    Dim transferRow As Variant
    Dim groupKey As String
    Dim groupInfo As Variant
    Dim keys As Variant
    Dim tempKey As Variant

    Dim stageCol As Long
    Dim nextStage As Long
    Dim nextCol As Long

    Dim centerName As String
    Dim transferDate As Date
    Dim stageStartDate As Date
    Dim nextStageDate As Date

    Dim hasNextStage As Boolean
    Dim i As Long
    Dim j As Long

    On Error GoTo ErrorHandler

    ' 현재 입고 차수의 물류 입고일
    stageCol = 9 + (stage - 1) * 3

    If Not TryGetChatTransferDate( _
        gInboundData(dataRow, stageCol + 2), stageStartDate) Then

        resultText = resultText & "      미정" & vbCrLf
        Exit Sub

    End If

    If Not IsArray(gTransferData) Then
        resultText = resultText & "      이송 자료 없음" & vbCrLf
        Exit Sub
    End If

    ' 다음 입고 차수의 물류 입고일 확인
    hasNextStage = False

    For nextStage = stage + 1 To 3

        nextCol = 9 + (nextStage - 1) * 3

        If SafeCacheNumber(gInboundData(dataRow, nextCol)) > 0 Then

            If TryGetChatTransferDate( _
                gInboundData(dataRow, nextCol + 2), nextStageDate) Then

                hasNextStage = True
                Exit For

            End If

        End If

    Next nextStage

    ' PO + 모델명으로 이송 데이터 조회
    Set transferRows = GetTransferRowsFromCache(poNo, modelName)

    ' 날짜 + 물류센터 기준으로 집계
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    For Each transferRow In transferRows

        If TryGetChatTransferDate( _
            gTransferData(transferRow, 1), transferDate) Then

            ' 현재 입고 차수의 이송 날짜 범위
            If transferDate >= stageStartDate Then

                If Not hasNextStage Or transferDate < nextStageDate Then

                    centerName = ChatText(gTransferData(transferRow, 2))

                    ' 날짜 + 센터를 조합한 그룹 키
                    groupKey = Format$(transferDate, "yyyymmdd") & _
                               ChrW(30) & centerName

                    If dict.Exists(groupKey) Then

                        groupInfo = dict(groupKey)

                        groupInfo(2) = CDbl(groupInfo(2)) + _
                            SafeCacheNumber(gTransferData(transferRow, 7))

                        dict(groupKey) = groupInfo

                    Else

                        dict.Add groupKey, Array( _
                            InboundDateLabel(transferDate), _
                            centerName, _
                            SafeCacheNumber(gTransferData(transferRow, 7)))

                    End If

                End If

            End If

        End If

    Next transferRow

    If dict.Count = 0 Then

        resultText = resultText & _
            "      " & InboundDateLabel(stageStartDate) & _
            " (이송 내역 없음)" & vbCrLf

        Exit Sub

    End If

    ' 날짜순 정렬
    keys = dict.keys

    For i = LBound(keys) To UBound(keys) - 1

        For j = i + 1 To UBound(keys)

            If CStr(keys(i)) > CStr(keys(j)) Then

                tempKey = keys(i)
                keys(i) = keys(j)
                keys(j) = tempKey

            End If

        Next j

    Next i

    ' 결과 출력
    For i = LBound(keys) To UBound(keys)

        groupInfo = dict(CStr(keys(i)))

        resultText = resultText & _
            "      -. " & CStr(groupInfo(0)) & _
            " | " & CStr(groupInfo(1)) & _
            " | " & Format$(CDbl(groupInfo(2)), "#,##0.##") & _
            " EA" & vbCrLf

    Next i

    Exit Sub

ErrorHandler:

    resultText = resultText & _
        "      이송 내역 조회 오류: " & Err.Description & vbCrLf

End Sub

' =========================================================
' 6. 값 변환 함수
' =========================================================
Private Function SalesPlanMonth(ByVal planText As String) As Long

    Dim yearPos As Long
    Dim monthPos As Long
    Dim planYear As Long

    planText = Trim$(planText)

    yearPos = InStr(1, planText, "년", vbTextCompare)
    monthPos = InStr(1, planText, "월", vbTextCompare)

    If monthPos = 0 Then Exit Function

    If yearPos = 0 Then
        SalesPlanMonth = Val(Left$(planText, monthPos - 1))
        Exit Function
    End If

    planYear = Val(Left$(planText, yearPos - 1))
    If planYear < 100 Then planYear = planYear + 2000

    SalesPlanMonth = planYear * 100 + _
        CLng(Val(Mid$(planText, yearPos + 1, monthPos - yearPos - 1)))

End Function

Private Function HasArrivalDate(ByVal v As Variant) As Boolean

    HasArrivalDate = (ChatInboundDateText(v) <> "미정")

End Function

Private Function InboundDateLabel(ByVal v As Variant) As String

    InboundDateLabel = Replace$(ChatInboundDateText(v), "-", "/")

End Function

Private Function ChatInboundDateText(ByVal v As Variant) As String

    Dim dt As Date
    Dim s As String

    s = SafeCacheText(v)

    If s = "" Or s = "-" Or s = "미정" Then
        ChatInboundDateText = "미정"
        Exit Function
    End If

    If IsNumeric(v) Then

        If CDbl(v) <= 0 Then
            ChatInboundDateText = "미정"
            Exit Function
        End If

        On Error GoTo InvalidDate
        dt = DateSerial(1899, 12, 30) + Fix(CDbl(v))

    ElseIf IsDate(v) Then

        dt = CDate(v)

    Else

        ChatInboundDateText = s
        Exit Function

    End If

    ChatInboundDateText = Format$(dt, "mm/dd") & _
        "(" & Mid$(DAY_NAMES, Weekday(dt), 1) & ")"

    Exit Function

InvalidDate:

    ChatInboundDateText = "미정"

End Function

Private Function TryGetChatTransferDate( _
    ByVal v As Variant, _
    ByRef dt As Date) As Boolean

    Dim s As String
    Dim digits As String
    Dim i As Long

    Dim Y As Long
    Dim m As Long
    Dim d As Long

    On Error GoTo InvalidDate

    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function

    If VarType(v) = vbDate Then
        dt = DateValue(CDate(v))
        TryGetChatTransferDate = True
        Exit Function
    End If

    s = Trim$(CStr(v))

    If s = "" Or s = "-" Or s = "미정" Then Exit Function

    ' YYYYMMDD 문자 날짜
    digits = Replace$(Replace$(Replace$(s, "-", ""), "/", ""), ".", "")

    If Len(digits) = 8 And IsNumeric(digits) Then

        Y = CLng(Left$(digits, 4))
        m = CLng(Mid$(digits, 5, 2))
        d = CLng(Right$(digits, 2))
        dt = DateSerial(Y, m, d)

        If Year(dt) = Y And Month(dt) = m And Day(dt) = d Then
            TryGetChatTransferDate = True
            Exit Function
        End If

    End If

    ' Excel 날짜 일련번호
    If IsNumeric(v) Then
        If CDbl(v) > 0 Then
            dt = DateValue(DateSerial(1899, 12, 30) + CDbl(v))
            TryGetChatTransferDate = True
            Exit Function
        End If
    End If

    ' 일반 날짜 문자열
    If IsDate(s) Then
        dt = DateValue(CDate(s))
        TryGetChatTransferDate = True
        Exit Function
    End If

    ' 연도 없는 MM-DD 형태 (괄호와 요일 제거)
    s = Replace$(Replace$(s, "(", ""), ")", "")

    For i = 1 To Len(DAY_NAMES)
        s = Replace$(s, Mid$(DAY_NAMES, i, 1), "")
    Next i

    s = Trim$(Replace$(s, "/", "-"))

    If Len(s) = 5 And Mid$(s, 3, 1) = "-" Then

        m = Val(Left$(s, 2))
        d = Val(Right$(s, 2))
        dt = DateSerial(Year(Date), m, d)

        TryGetChatTransferDate = (Month(dt) = m And Day(dt) = d)

    End If

    Exit Function

InvalidDate:

    TryGetChatTransferDate = False

End Function

Private Function ChatQuantityText(ByVal v As Variant) As String

    Dim s As String

    s = Replace$(SafeCacheText(v), ",", "")

    If IsNumeric(s) Then
        ChatQuantityText = Format$(CDbl(s), "#,##0.##") & " EA"
    Else
        ChatQuantityText = "미정"
    End If

End Function

' =========================================================
' 7. 자동완성
' =========================================================
Private Sub InitializeChatAutocomplete()

    Set mList = Me.Controls.Add("Forms.ListBox.1", "lstModelSuggestions", True)

    With mList
        .Left = mInput.Left
        .Top = mInput.Top - 105
        .Width = mInput.Width
        .Height = 100
        .Visible = False
        .ColumnCount = 1
        .IntegralHeight = False
        .Font.Name = "맑은 고딕"
        .Font.Size = 10
    End With

    Set mInputHandler = New clsChatInput
    mInputHandler.Initialize mInput, mList

End Sub

Public Sub UpdateChatSuggestions(ByVal keyword As String)

    Dim modelName As Variant

    If mUpdatingSuggestions Then Exit Sub

    keyword = Trim$(keyword)

    mList.Visible = False
    mList.Clear
    mList.ListIndex = -1

    If Len(keyword) = 0 Then Exit Sub
    If Not EnsureSCMCache Then Exit Sub

    For Each modelName In FindModelsFromCache(keyword)
        mList.AddItem CStr(modelName)
    Next modelName

    mList.Visible = (mList.ListCount > 0)

End Sub

Public Sub SelectChatSuggestion(ByVal selectedModel As String)

    mUpdatingSuggestions = True

    mInput.Value = selectedModel
    mList.Visible = False
    mList.ListIndex = -1

    mUpdatingSuggestions = False

    mInput.SetFocus

End Sub

' =========================================================
' 8. 폼 크기 변경
' =========================================================
Private Sub UserForm_Resize()

    Dim formWidth As Single
    Dim formHeight As Single

    If Not mFormReady Or mResizing Then Exit Sub

    On Error GoTo ResizeExit

    mResizing = True

    formWidth = Me.InsideWidth
    formHeight = Me.InsideHeight

    ' 최소 크기 제한
    If formWidth < MIN_CHAT_WIDTH Then
        Me.Width = MIN_CHAT_WIDTH + (Me.Width - Me.InsideWidth)
        GoTo ResizeExit
    End If

    If formHeight < MIN_CHAT_HEIGHT Then
        Me.Height = MIN_CHAT_HEIGHT + (Me.Height - Me.InsideHeight)
        GoTo ResizeExit
    End If

    Me.Controls("lblHeader").Width = formWidth

    With mHistory
        .Width = formWidth - 56
        .Height = formHeight - 140 - .Top
    End With

    Me.Controls("btnReset").Top = formHeight - 130

    With mInput
        .Top = formHeight - 85
        .Width = formWidth - 120
    End With

    With Me.Controls("btnSend")
        .Top = formHeight - 85
        .Left = formWidth - .Width - 44
    End With

    With mList
        .Width = mInput.Width
        .Left = mInput.Left
        .Top = mInput.Top - .Height
    End With

    ResizeChatMessages
    UpdateChatScroll

ResizeExit:

    mResizing = False

End Sub

Private Sub ResizeChatMessages()

    Dim ctl As Object

    For Each ctl In mHistory.Controls
        ctl.Width = mHistory.InsideWidth - 16
    Next ctl

End Sub
