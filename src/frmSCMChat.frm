VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSCMChat 
   Caption         =   "SCM 물류 챗봇"
   ClientHeight    =   1170
   ClientLeft      =   -290
   ClientTop       =   -1050
   ClientWidth     =   1720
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
Private mLogo As MSForms.Image      ' 헤더 로고
Private mBotPicture As Object       ' 봇 아이콘 그림 (디자인 화면의 imgBot)

Private mIndent As Single           ' 현재 글자 시작 위치
Private mTurnTop As Single          ' 봇 답변 말풍선 시작 위치
Private mInBotTurn As Boolean       ' 봇 답변 작성 중 여부

Private mUpdatingSuggestions As Boolean
Private mResizing As Boolean
Private mFormReady As Boolean

Private mPickList As Collection     ' 번호로 고를 수 있는 모델 목록 (자연어 검색 결과)

Private mLabelCount As Long
Private mContentHeight As Single

Private Const MIN_CHAT_WIDTH As Single = 400     ' 미니 표 6열이 들어가는 최소 폭
Private Const MIN_CHAT_HEIGHT As Single = 450
Private Const CHAT_LINE_HEIGHT As Single = 18
Private Const CHAT_LINE_GAP As Single = 8

Private Const CLR_BLUE As Long = 8268311    ' RGB(23, 42, 126) 로고 남색
Private Const CLR_HEADER As Long = 8268311  ' 헤더 배경 = 로고 남색
Private Const CLR_DARK As Long = 2960685    ' RGB(45, 45, 45)
Private Const CLR_GRAY As Long = 9539985    ' RGB(145, 145, 145)
Private Const CLR_RED As Long = 220         ' RGB(220, 0, 0)
Private Const HEADER_HEIGHT As Single = 60
Private Const LOGO_HEIGHT As Single = 40      ' 헤더(60) 안 위아래 여백 10pt
Private Const LOGO_LEFT As Single = 12        ' 대화창 왼쪽 끝과 맞춤
Private Const LOGO_RATIO As Single = 4.71     ' 그림 비율을 못 읽을 때만 사용

Private Const TEXT_LEFT As Single = 8         ' 말풍선 밖 글자 시작 위치
Private Const BOT_ICON_SIZE As Single = 28    ' 봇 아이콘 크기
Private Const BUBBLE_PAD As Single = 8        ' 말풍선 안쪽 여백
Private Const CLR_BUBBLE_BACK As Long = 16644340   ' RGB(244, 248, 253)
Private Const CLR_BUBBLE_LINE As Long = 15454910   ' RGB(190, 210, 235)
Private Const CLR_USER_BACK As Long = 16444380     ' RGB(220, 235, 250)
Private Const CLR_USER_TEXT As Long = 8268311      ' RGB(23, 42, 126)
Private Const CLR_SEP As Long = 13813438           ' RGB(190, 198, 210) 구분자 | 색
Private Const CLR_TABLE_HEAD As Long = 16446446    ' RGB(238, 243, 250) 표 머리글 배경
Private Const CLR_TABLE_LINE As Long = 15788259    ' RGB(227, 232, 240) 표 차수 구분선
Private Const CLR_HEAD_TEXT As Long = 8022879      ' RGB(95, 107, 122) 표 머리글 글자

Private Const INDENT_STEP As Single = 14     ' 결과 한 단계 들여쓰기

Private Const DAY_NAMES As String = "일월화수목금토"

' =========================================================
' 1. 폼 이벤트
' =========================================================
Private Sub UserForm_Initialize()

    FindBotIcon
    BuildChatInterface
    InitializeChatAutocomplete

    Me.StartUpPosition = 0
    mFormReady = True

    LayoutChat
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
    mIndent = TEXT_LEFT
    mInBotTurn = False

    Me.Caption = "SCM 물류 챗봇"
    Me.Width = 430
    Me.Height = 650
    Me.backColor = RGB(248, 249, 251)

    ' 상단 헤더 (로고 남색 배경 + 흰색 반전 로고)
    With Me.Controls.Add("Forms.Label.1", "lblHeader")
        .Left = 0
        .Top = 0
        .Width = Me.InsideWidth
        .Height = HEADER_HEIGHT
        .Caption = ""
        .backColor = CLR_HEADER
    End With

    With Me.Controls.Add("Forms.Label.1", "lblHeaderTop")
        .Left = 0
        .Top = 0
        .Width = Me.InsideWidth
        .Height = 3
        .Caption = ""
        .backColor = CLR_BLUE
        .Visible = False
    End With

    With Me.Controls.Add("Forms.Label.1", "lblHeaderLine")
        .Left = 0
        .Top = HEADER_HEIGHT - 3
        .Width = Me.InsideWidth
        .Height = 3
        .Caption = ""
        .backColor = CLR_BLUE
        .Visible = False
    End With

    PlaceHeaderLogo

    ' 대화 출력 영역 (크기는 LayoutChat에서 창에 맞춤)
    Set mHistory = Me.Controls.Add("Forms.Frame.1", "fraChatHistory")

    With mHistory
        .Left = 12
        .Top = HEADER_HEIGHT + 8
        .Width = Me.InsideWidth - 24
        .Height = 420
        .Caption = ""
        .backColor = RGB(255, 255, 255)
        .BorderStyle = 0
        .ScrollBars = 2
        .ScrollHeight = 420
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

' 디자인 화면에 넣어 둔 imgLogo를 헤더 왼쪽에 배치
' imgLogo가 없거나 그림이 비어 있으면 파란 글자 헤더로 표시
Private Sub PlaceHeaderLogo()

    Dim ctl As MSForms.Control
    Dim ratio As Double

    Set mLogo = Nothing

    For Each ctl In Me.Controls
        If ctl.Name = "imgLogo" Then
            Set mLogo = ctl
            Exit For
        End If
    Next ctl

    If mLogo Is Nothing Then
        ShowTextHeader
        Exit Sub
    End If

    If mLogo.Picture Is Nothing Then
        Set mLogo = Nothing
        ShowTextHeader
        Exit Sub
    End If

    ratio = LOGO_RATIO
    If mLogo.Picture.Height > 0 Then ratio = mLogo.Picture.Width / mLogo.Picture.Height

    With mLogo
        .PictureSizeMode = fmPictureSizeModeZoom
        .PictureAlignment = fmPictureAlignmentTopLeft
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .Height = LOGO_HEIGHT
        .Width = LOGO_HEIGHT * ratio
        .Top = (HEADER_HEIGHT - LOGO_HEIGHT) / 2           ' 헤더 세로 가운데
        .Left = LOGO_LEFT                                   ' 왼쪽 배치
        .Visible = True
        .ZOrder fmZOrderFront
    End With

End Sub

Private Sub ShowTextHeader()

    With Me.Controls("lblHeader")
        .Caption = "  SCM 물류 챗봇"
        .backColor = CLR_HEADER
        .ForeColor = RGB(255, 255, 255)
        .Font.Name = "맑은 고딕"
        .Font.Size = 14
        .Font.Bold = True
        .TextAlign = 1
    End With

    Me.Controls("lblHeaderTop").Visible = False
    Me.Controls("lblHeaderLine").Visible = False

End Sub

' 디자인 화면에 넣어 둔 imgBot의 그림을 보관하고, 원본 컨트롤은 숨김
' imgBot이 없으면 아이콘 없이 말풍선만 표시
Private Sub FindBotIcon()

    Dim ctl As Object

    Set mBotPicture = Nothing

    For Each ctl In Me.Controls
        If ctl.Name = "imgBot" Then
            ctl.Visible = False
            If Not ctl.Picture Is Nothing Then Set mBotPicture = ctl.Picture
            Exit For
        End If
    Next ctl

End Sub

Private Sub AddChatButton( _
    ByVal controlName As String, _
    ByVal buttonText As String, _
    ByVal x As Single, _
    ByVal Y As Single, _
    ByVal w As Single, _
    ByVal h As Single)

    Dim Btn As MSForms.CommandButton
    Dim handler As clsChatButton

    Set Btn = Me.Controls.Add("Forms.CommandButton.1", controlName)

    With Btn
        .Left = x
        .Top = Y
        .Width = w
        .Height = h
        .Caption = buttonText
        .Font.Name = "맑은 고딕"
        .Font.Size = 9
        .backColor = RGB(220, 235, 250)
        .ForeColor = CLR_BLUE
    End With

    Set handler = New clsChatButton
    Set handler.Btn = Btn
    mButtonHandlers.Add handler

End Sub

Private Sub ShowGreeting()

    BeginBotTurn
    AppendChat "안녕하세요! SCM 물류 챗봇입니다."
    AppendChat "모델명이나 제품 이름으로 물어보세요."
    AppendChat "예) MODEL-001 / 냉난방 16평 / 할인점 6평"
    AppendChat "     제습기 20리터 언제 와? / 다음주 A센터 입고"
    EndBotTurn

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
    mIndent = TEXT_LEFT
    mInBotTurn = False
    Set mPickList = Nothing

    NLReset                         ' 자연어사전·동의어 시트 다시 읽기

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
    Dim pickedModel As String

    userMessage = Trim$(CStr(mInput.Value))

    If userMessage = "" Then Exit Sub

    AddUserMessage userMessage
    ClearInput

    BeginBotTurn

    If Not EnsureSCMCache Then
        AppendChat "SCM 데이터를 불러오지 못했습니다."
    ElseIf ModelExistsInCache(userMessage) Then
        ShowInboundResults userMessage
    ElseIf TryPickNumber(userMessage, pickedModel) Then
        ShowNamedResult pickedModel
    Else
        ShowNaturalAnswer userMessage
    End If

    EndBotTurn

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

    NewChatLabel message, mIndent, fontColor, isBold, False

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT

End Sub

Private Sub AddChatLineParts( _
    ByVal labelText As String, _
    ByVal valueText As String, _
    ByVal labelColor As Long, _
    ByVal isBold As Boolean)

    Dim lbl As MSForms.Label

    Set lbl = NewChatLabel(labelText, mIndent, labelColor, isBold, True)

    NewChatLabel valueText, lbl.Left + lbl.Width, CLR_RED, isBold, True

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT

End Sub

Private Function NewChatLabel( _
    ByVal captionText As String, _
    ByVal leftPos As Single, _
    ByVal fontColor As Long, _
    ByVal isBold As Boolean, _
    ByVal fitText As Boolean, _
    Optional ByVal namePrefix As String = "lblChat") As MSForms.Label

    Dim lbl As MSForms.Label

    mLabelCount = mLabelCount + 1

    Set lbl = mHistory.Controls.Add("Forms.Label.1", namePrefix & mLabelCount)

    With lbl
        .Left = leftPos
        .Top = mContentHeight
        If Not fitText Then .Width = mHistory.InsideWidth - leftPos - 16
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

' ---------------------------------------------------------
' 봇 답변 말풍선: BeginBotTurn ~ EndBotTurn 사이의 글을 한 상자로 묶음
' ---------------------------------------------------------
Private Function BubbleLeft() As Single

    If mBotPicture Is Nothing Then
        BubbleLeft = TEXT_LEFT
    Else
        BubbleLeft = TEXT_LEFT + BOT_ICON_SIZE + 8
    End If

End Function

Private Sub BeginBotTurn()

    mInBotTurn = True
    mTurnTop = mContentHeight
    mContentHeight = mContentHeight + BUBBLE_PAD
    mIndent = BubbleLeft() + BUBBLE_PAD

End Sub

Private Sub EndBotTurn()

    Dim bubble As MSForms.Label
    Dim icon As MSForms.Image

    If Not mInBotTurn Then Exit Sub

    mInBotTurn = False
    mIndent = TEXT_LEFT
    mContentHeight = mContentHeight + BUBBLE_PAD

    ' 말풍선 배경 (글자 뒤로 보냄)
    mLabelCount = mLabelCount + 1
    Set bubble = mHistory.Controls.Add("Forms.Label.1", "lblBubble" & mLabelCount)

    With bubble
        .Left = BubbleLeft()
        .Top = mTurnTop
        .Width = mHistory.InsideWidth - .Left - 8
        .Height = mContentHeight - mTurnTop
        .Caption = ""
        .BackStyle = fmBackStyleOpaque
        .backColor = CLR_BUBBLE_BACK
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_BUBBLE_LINE
        .ZOrder fmZOrderBack
    End With

    ' 봇 아이콘
    If Not mBotPicture Is Nothing Then

        mLabelCount = mLabelCount + 1
        Set icon = mHistory.Controls.Add("Forms.Image.1", "imgBotIcon" & mLabelCount)

        With icon
            Set .Picture = mBotPicture
            .PictureSizeMode = fmPictureSizeModeZoom
            .BorderStyle = fmBorderStyleNone
            .BackStyle = fmBackStyleTransparent
            .Left = TEXT_LEFT
            .Top = mTurnTop
            .Width = BOT_ICON_SIZE
            .Height = BOT_ICON_SIZE
        End With

    End If

    mContentHeight = mContentHeight + CHAT_LINE_GAP

    UpdateChatScroll

End Sub

' ---------------------------------------------------------
' 내가 입력한 모델명: 오른쪽 정렬 말풍선
' ---------------------------------------------------------
Private Sub AddUserMessage(ByVal message As String)

    Const PAD_X As Single = 10
    Const PAD_Y As Single = 6

    Dim txt As MSForms.Label
    Dim bubble As MSForms.Label
    Dim topPos As Single
    Dim n As Long

    topPos = mContentHeight
    mLabelCount = mLabelCount + 1
    n = mLabelCount

    ' 글자 (글자 길이에 맞춰 폭 자동)
    Set txt = mHistory.Controls.Add("Forms.Label.1", "lblUserText" & n)

    With txt
        .WordWrap = False
        .AutoSize = True
        .Caption = message
        .BackStyle = fmBackStyleTransparent
        .ForeColor = CLR_USER_TEXT
        .Font.Name = "맑은 고딕"
        .Font.Size = 10
        .Font.Bold = True
        .Top = topPos + PAD_Y
    End With

    ' 배경 상자 (오른쪽 끝을 봇 말풍선과 맞춤)
    Set bubble = mHistory.Controls.Add("Forms.Label.1", "lblUserBubble" & n)

    With bubble
        .Caption = ""
        .Width = txt.Width + PAD_X * 2
        .Height = txt.Height + PAD_Y * 2
        .Left = mHistory.InsideWidth - 8 - .Width
        .Top = topPos
        .BackStyle = fmBackStyleOpaque
        .backColor = CLR_USER_BACK
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_BUBBLE_LINE
        .ZOrder fmZOrderBack
    End With

    txt.Left = bubble.Left + PAD_X

    mContentHeight = topPos + bubble.Height + CHAT_LINE_GAP

    UpdateChatScroll

End Sub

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
' 출력 형식
'   MODEL-001
'   총 12건 | 진행 중 1 | 입고완료 11
'   ─────
'   ▶ 진행 중                                   (PO마다 흰 상자 + 미니 표)
'     [27년 01월] PO 1000000001                      448 EA
'     차수  선적수량  입항일     입고일  물류센터  수량
'     1차        448  12/13(일)  미정
'   ─────
'   ▷ 입고완료                                  (최근 것부터, 열 맞춤)
'   [12월 매출] PO 1000000002 | 224 EA | 11/26(목) A센터
Private Sub ShowInboundResults(ByVal modelName As String)

    Dim rowList As Collection
    Dim sortedRows() As Long
    Dim isDone() As Boolean

    Dim doneLines As Collection
    Dim lineLabels As Collection

    Dim i As Long
    Dim activeCount As Long
    Dim doneCount As Long
    Dim activeColor As Long

    On Error GoTo ErrorHandler

    Set rowList = GetModelRowsFromCache(modelName)

    If rowList.Count = 0 Then
        AppendChat "검색 결과가 없습니다. 물류관리팀에 문의 바랍니다."
        Exit Sub
    End If

    sortedRows = SortRowsByPlanMonth(rowList)
    ReDim isDone(1 To rowList.Count)

    For i = 1 To rowList.Count
        isDone(i) = (ChatText(gInboundData(sortedRows(i), 8)) = "입고완료")
        If isDone(i) Then doneCount = doneCount + 1 Else activeCount = activeCount + 1
    Next i

    ' 모델명 + 요약
    AddChatLine modelName, CLR_BLUE, True

    If activeCount > 0 Then activeColor = CLR_RED Else activeColor = CLR_DARK

    AddItemsLine mIndent, _
        Array("총 " & rowList.Count & "건", "진행 중 " & activeCount, "입고완료 " & doneCount), _
        Array(CLR_DARK, activeColor, CLR_GRAY), 0

    ' 진행 중 PO (매출계획 월 순서, 상세)
    If activeCount > 0 Then

        AddDivider
        AddChatLine "▶ 진행 중", CLR_BLUE, True

        For i = 1 To rowList.Count
            If Not isDone(i) Then AddActivePOCard sortedRows(i), modelName
        Next i

    End If

    ' 입고완료 PO (최근 것부터, 한 줄씩)
    If doneCount > 0 Then

        AddDivider
        AddChatLine "▷ 입고완료", CLR_GRAY, True

        Set doneLines = New Collection

        For i = rowList.Count To 1 Step -1
            If isDone(i) Then
                Set lineLabels = New Collection
                AddCompletedPOLine sortedRows(i), modelName, lineLabels
                doneLines.Add lineLabels
            End If
        Next i

        ' 열 맞춤: PO 왼쪽 | 수량 오른쪽 | 입고일·센터 왼쪽
        AlignColumns doneLines, Array(False, True, False)

    End If

    UpdateChatScroll

    Exit Sub

ErrorHandler:

    AppendChat "입고 일정 조회 중 오류가 발생했습니다: " & Err.Description

End Sub

' =========================================================
' 5-1. 자연어 질문 (modNLSearch)
' =========================================================
Private Sub ShowNaturalAnswer(ByVal question As String)

    Dim r As Object
    Dim models As Collection
    Dim best As Long
    Dim i As Long

    On Error GoTo ErrorHandler

    Set r = NLParse(question)

    ' 기간이나 물류센터가 있으면 입고 목록
    If r("hasPeriod") Or r("center") <> "" Then
        ShowPeriodReport r
        Exit Sub
    End If

    Set models = r("models")
    best = r("best")

    If models.Count = 0 Then

        If r("hasProduct") Then
            AddChatLine "‘" & r("terms") & "’에 맞는 모델을 찾지 못했습니다.", CLR_DARK, True
        Else
            AddChatLine "질문을 이해하지 못했습니다.", CLR_DARK, True
        End If

        AppendChat "모델명이나 제품 이름·평형으로 다시 물어봐 주세요."
        AppendChat "예) 냉난방 16평 / 제습기 20리터 / 이번주 벽걸이 입고"

        If Not NLEnsure Then AppendChat "(‘" & NL_DICT_SHEET & "’ 시트를 찾지 못했습니다.)"

        Exit Sub

    End If

    If r("relaxed") Then

        AddChatLine "‘" & r("terms") & "’와 정확히 맞는 모델이 없습니다.", CLR_DARK, True
        AppendChat "비슷한 모델입니다. 번호를 입력하면 조회합니다."
        ShowPickList models, 1

    ElseIf best >= 1 And best <= 3 Then

        ' 가장 잘 맞는 모델 1~3개는 바로 조회
        For i = 1 To best
            If i > 1 Then AddDivider
            ShowNamedResult CStr(models(i))
        Next i

        If models.Count > best Then
            AddDivider
            AddChatLine "다른 후보 (번호를 입력하면 조회합니다)", CLR_GRAY, True
            ShowPickList models, best + 1
        Else
            Set mPickList = Nothing
        End If

    Else

        AddChatLine "‘" & r("terms") & "’에 해당하는 모델이 " & models.Count & "개 있습니다.", CLR_DARK, True
        AppendChat "번호를 입력하면 조회합니다."
        ShowPickList models, 1

    End If

    UpdateChatScroll
    Exit Sub

ErrorHandler:

    AppendChat "질문 처리 중 오류가 발생했습니다: " & Err.Description

End Sub

' 영업 명칭(회색) + 기존 입고 일정 결과
Private Sub ShowNamedResult(ByVal modelName As String)

    Dim nm As String

    nm = NLNameOf(modelName)
    If nm <> "" Then AddChatLine nm, CLR_GRAY, False

    If ModelExistsInCache(modelName) Then
        ShowInboundResults modelName
    Else
        ' 사전에는 있지만 입고 일정에 없는 모델
        AddChatLine modelName, CLR_BLUE, True
        AppendChat "현재 입고 일정에 없는 모델입니다. 물류관리팀에 문의 바랍니다."
    End If

End Sub

' 번호 목록: "1) | MODEL-001 | 8평 벽걸이 | 진행 중 2 / 총 5건"
Private Sub ShowPickList(ByVal models As Collection, ByVal startIndex As Long)

    Const MAX_PICK As Long = 15

    Dim lines As New Collection
    Dim lineLabels As Collection
    Dim i As Long
    Dim nm As String
    Dim modelName As String

    Set mPickList = New Collection

    For i = startIndex To models.Count

        If mPickList.Count >= MAX_PICK Then Exit For

        modelName = CStr(models(i))
        mPickList.Add modelName

        nm = NLNameOf(modelName)
        If nm = "" Then nm = "-"

        Set lineLabels = New Collection
        AddItemsLine mIndent, _
            Array(mPickList.Count & ")", modelName, nm, ActiveText(modelName)), _
            Array(CLR_BLUE, CLR_DARK, CLR_GRAY, CLR_GRAY), 1, lineLabels
        lines.Add lineLabels

    Next i

    AlignColumns lines, Array(True, False, False, False)

    If models.Count - startIndex + 1 > MAX_PICK Then
        AppendChat "외 " & (models.Count - startIndex + 1 - MAX_PICK) & "개는 생략했습니다. 조건을 더 붙여 주세요."
    End If

End Sub

' "진행 중 2 / 총 5건"
Private Function ActiveText(ByVal modelName As String) As String

    Dim rowNo As Variant
    Dim total As Long
    Dim active As Long

    If Not ModelExistsInCache(modelName) Then
        ActiveText = "입고 일정 없음"
        Exit Function
    End If

    For Each rowNo In GetModelRowsFromCache(modelName)
        total = total + 1
        If ChatText(gInboundData(rowNo, 8)) <> "입고완료" Then active = active + 1
    Next rowNo

    ActiveText = "진행 중 " & active & " / 총 " & total & "건"

End Function

' 직전 번호 목록에서 고르기 ("2", "2번")
Private Function TryPickNumber(ByVal text As String, ByRef modelName As String) As Boolean

    Dim n As Long

    If mPickList Is Nothing Then Exit Function

    text = Trim$(Replace$(Replace$(text, "번", ""), ")", ""))

    If Len(text) = 0 Or Len(text) > 2 Then Exit Function
    If Not text Like String$(Len(text), "#") Then Exit Function

    n = CLng(text)
    If n < 1 Or n > mPickList.Count Then Exit Function

    modelName = mPickList(n)
    TryPickNumber = True

End Function

' 기간·물류센터 입고 목록 ("다음주 A센터 입고", "이번달 제습기")
Private Sub ShowPeriodReport(ByVal r As Object)

    Const MAX_LINES As Long = 30

    Dim models As Collection
    Dim pStart As Date
    Dim pEnd As Date
    Dim title As String
    Dim centerName As String

    Dim sortKeys() As String
    Dim items() As Variant
    Dim cnt As Long
    Dim totalQty As Double

    Dim m As Variant
    Dim rowNo As Variant
    Dim entry As Variant
    Dim parts As Variant
    Dim poNo As String
    Dim stage As Long
    Dim col As Long
    Dim d As Date
    Dim qty As Double

    Dim i As Long
    Dim j As Long
    Dim tmpK As String
    Dim tmpI As Variant
    Dim showCount As Long

    Dim lines As New Collection
    Dim lineLabels As Collection

    On Error GoTo ErrorHandler

    centerName = r("center")

    If r("hasPeriod") Then
        pStart = r("pStart")
        pEnd = r("pEnd")
        title = r("pLabel")
    Else
        pStart = Date
        pEnd = DateSerial(2999, 12, 31)
        title = "오늘 이후"
    End If

    If r("hasProduct") Then
        Set models = r("models")
        If models.Count = 0 Then
            AddChatLine "‘" & r("terms") & "’에 맞는 모델을 찾지 못했습니다.", CLR_DARK, True
            Exit Sub
        End If
    Else
        Set models = AllCacheModels()
    End If

    ReDim sortKeys(1 To 64)
    ReDim items(1 To 64)

    For Each m In models

        For Each rowNo In GetModelRowsFromCache(CStr(m))

            poNo = ChatText(gInboundData(rowNo, 3))

            For stage = 1 To 3

                col = 9 + (stage - 1) * 3

                If SafeCacheNumber(gInboundData(rowNo, col)) > 0 Then

                    For Each entry In StageInboundEntries(poNo, CStr(m), CLng(rowNo), stage)

                        parts = Split(CStr(entry), vbTab)

                        If UBound(parts) >= 3 Then

                            d = DateSerial(CLng(Left$(parts(3), 4)), _
                                           CLng(Mid$(parts(3), 5, 2)), _
                                           CLng(Right$(parts(3), 2)))

                            If d >= pStart And d <= pEnd Then

                                If centerName = "" Or CStr(parts(1)) = centerName Then

                                    If CStr(parts(2)) = "" Then
                                        qty = SafeCacheNumber(gInboundData(rowNo, col))
                                    Else
                                        qty = SafeCacheNumber(Replace$(CStr(parts(2)), " EA", ""))
                                    End If

                                    cnt = cnt + 1

                                    If cnt > UBound(sortKeys) Then
                                        ReDim Preserve sortKeys(1 To cnt * 2)
                                        ReDim Preserve items(1 To cnt * 2)
                                    End If

                                    sortKeys(cnt) = CStr(parts(3)) & CStr(m)
                                    items(cnt) = Array(CStr(parts(0)), CStr(m), qty, CStr(parts(1)))
                                    totalQty = totalQty + qty

                                End If

                            End If

                        End If

                    Next entry

                End If

            Next stage

        Next rowNo

    Next m

    ' 날짜 → 모델 순
    For i = 2 To cnt
        tmpK = sortKeys(i)
        tmpI = items(i)
        j = i - 1
        Do While j >= 1
            If sortKeys(j) <= tmpK Then Exit Do
            sortKeys(j + 1) = sortKeys(j)
            items(j + 1) = items(j)
            j = j - 1
        Loop
        sortKeys(j + 1) = tmpK
        items(j + 1) = tmpI
    Next i

    title = title & " 입고"
    If centerName <> "" Then title = title & " · " & centerName
    If r("hasProduct") Then title = title & " · " & r("terms")

    AddChatLine title, CLR_BLUE, True

    If cnt = 0 Then
        AppendChat "해당하는 입고 내역이 없습니다."
        UpdateChatScroll
        Exit Sub
    End If

    AddItemsLine mIndent, _
        Array("총 " & cnt & "건", "수량 " & QuantityText(totalQty)), _
        Array(CLR_DARK, CLR_DARK), 0

    AddDivider

    showCount = cnt
    If showCount > MAX_LINES Then showCount = MAX_LINES

    For i = 1 To showCount
        Set lineLabels = New Collection
        AddItemsLine mIndent, _
            Array(items(i)(0), items(i)(1), QuantityText(CDbl(items(i)(2))), items(i)(3)), _
            Array(CLR_DARK, CLR_DARK, CLR_DARK, CLR_GRAY), 0, lineLabels
        lines.Add lineLabels
    Next i

    AlignColumns lines, Array(False, False, True, False)

    If cnt > MAX_LINES Then
        AppendChat "외 " & (cnt - MAX_LINES) & "건은 생략했습니다. 제품 이름이나 센터를 함께 입력하면 줄어듭니다."
    End If

    UpdateChatScroll
    Exit Sub

ErrorHandler:

    AppendChat "입고 목록 조회 중 오류가 발생했습니다: " & Err.Description

End Sub

' 입고 일정에 있는 모든 모델 (기간·센터만 물었을 때)
Private Function AllCacheModels() As Collection

    Dim result As New Collection
    Dim seen As Object
    Dim i As Long
    Dim nm As String

    Set seen = CreateObject("Scripting.Dictionary")
    seen.CompareMode = vbTextCompare

    If IsArray(gInboundData) Then
        For i = 2 To UBound(gInboundData, 1)
            nm = SafeCacheText(gInboundData(i, 6))
            If nm <> "" Then
                If Not seen.Exists(nm) Then
                    seen.Add nm, True
                    result.Add nm
                End If
            End If
        Next i
    End If

    Set AllCacheModels = result

End Function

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

' ---------------------------------------------------------
' 진행 중 PO 1건 (흰 상자 + 미니 표)
'   [12월 매출] PO 1000000003                         800 EA
'   차수  선적수량 입항일       입고일      물류센터      수량      ← 머리글 (연한 배경)
'   1차    640  12/04(금)   12/08(화)   A센터      320
'                           12/08(화)   B센터      160
'   ─────────────────────────────────────────────          ← 차수 구분선
'   2차    160  12/05(토)   12/11(금)   A센터      320
' ---------------------------------------------------------
Private Sub AddActivePOCard(ByVal dataRow As Long, ByVal modelName As String)

    Const CARD_PAD As Single = 4
    Const TEXT_PAD As Single = 6

    Dim card As MSForms.Label
    Dim qtyLbl As MSForms.Label
    Dim cardTop As Single
    Dim poNo As String
    Dim stage As Long
    Dim col As Long
    Dim textLeft As Single
    Dim rows As New Collection

    poNo = ChatText(gInboundData(dataRow, 3))
    textLeft = mIndent + TEXT_PAD

    mContentHeight = mContentHeight + 2
    cardTop = mContentHeight
    mContentHeight = mContentHeight + CARD_PAD

    ' 제목 줄: 왼쪽 PO, 오른쪽 발주 수량
    NewChatLabel "[" & planText(dataRow) & "] PO " & poNo, textLeft, CLR_BLUE, True, True

    Set qtyLbl = NewChatLabel(ChatQuantityText(gInboundData(dataRow, 7)), textLeft, _
                              CLR_BLUE, True, True, "lblRight")
    qtyLbl.Left = mHistory.InsideWidth - 16 - TEXT_PAD - qtyLbl.Width

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT + 2

    ' 머리글 행
    AddTableBand "lblTblHead", textLeft - 2, CHAT_LINE_HEIGHT, CLR_TABLE_HEAD

    AddTableRow rows, textLeft, _
        Array("차수", "선적수량", "입항일", "입고일", "물류센터", "수량"), _
        Array(CLR_HEAD_TEXT, CLR_HEAD_TEXT, CLR_HEAD_TEXT, CLR_HEAD_TEXT, CLR_HEAD_TEXT, CLR_HEAD_TEXT), _
        False

    ' 1차 입고 (I:K열)
    AddStageRows 1, dataRow, poNo, modelName, rows, textLeft

    ' 1차 입항예정일이 있을 때만 2차(L:N), 3차(O:Q) 표시
    If HasArrivalDate(gInboundData(dataRow, 10)) Then

        For stage = 2 To 3

            col = 9 + (stage - 1) * 3

            If SafeCacheNumber(gInboundData(dataRow, col)) > 0 Then
                If HasArrivalDate(gInboundData(dataRow, col + 1)) Then
                    AddStageRows stage, dataRow, poNo, modelName, rows, textLeft
                End If
            End If

        Next stage

    End If

    ' 열 맞춤 (선적수량·수량은 오른쪽 정렬)
    AlignTable rows, textLeft, Array(False, True, False, False, False, True)

    mContentHeight = mContentHeight + CARD_PAD

    ' 흰 상자 (글자 뒤로 보냄)
    mLabelCount = mLabelCount + 1
    Set card = mHistory.Controls.Add("Forms.Label.1", "lblCard" & mLabelCount)

    With card
        .Left = mIndent
        .Top = cardTop
        .Width = mHistory.InsideWidth - .Left - 16
        .Height = mContentHeight - cardTop
        .Caption = ""
        .BackStyle = fmBackStyleOpaque
        .backColor = RGB(255, 255, 255)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_BUBBLE_LINE
        .ZOrder fmZOrderBack
    End With

    mContentHeight = mContentHeight + 4

End Sub

' 차수 1개의 표 행 (이송이 여러 건이면 아래 행으로 이어짐)
Private Sub AddStageRows( _
    ByVal stage As Long, _
    ByVal dataRow As Long, _
    ByVal poNo As String, _
    ByVal modelName As String, _
    ByVal rows As Collection, _
    ByVal textLeft As Single)

    Dim col As Long
    Dim shipQty As String
    Dim arrival As String
    Dim entries As Collection
    Dim parts As Variant
    Dim inDate As String
    Dim center As String
    Dim inQty As String
    Dim items As Variant
    Dim i As Long

    col = 9 + (stage - 1) * 3       ' 수량 열 (다음 열: 입항일, 입고일)

    ' 2차부터는 위에 얇은 구분선
    If stage > 1 Then
        AddTableBand "lblTblLine", textLeft - 2, 1, CLR_TABLE_LINE
        mContentHeight = mContentHeight + 2
    End If

    shipQty = Replace$(ChatQuantityText(gInboundData(dataRow, col)), " EA", "")
    arrival = InboundDateLabel(gInboundData(dataRow, col + 1))

    Set entries = StageInboundEntries(poNo, modelName, dataRow, stage)

    For i = 1 To entries.Count

        parts = Split(entries(i), vbTab)

        inDate = parts(0)
        center = ""
        inQty = ""
        If UBound(parts) >= 1 Then center = parts(1)
        If UBound(parts) >= 2 Then inQty = Replace$(parts(2), " EA", "")

        If i = 1 Then
            items = Array(stage & "차", shipQty, arrival, inDate, center, inQty)
        Else
            items = Array("", "", "", inDate, center, inQty)
        End If

        AddTableRow rows, textLeft, items, ItemColors(items), True

    Next i

End Sub

' 표 한 행: 라벨을 만들어 rows에 모음 (위치는 AlignTable에서 맞춤)
Private Sub AddTableRow( _
    ByVal rows As Collection, _
    ByVal textLeft As Single, _
    ByVal items As Variant, _
    ByVal colors As Variant, _
    ByVal boldFirst As Boolean)

    Dim rowLabels As New Collection
    Dim i As Long
    Dim k As Long

    For i = LBound(items) To UBound(items)
        k = i - LBound(items)
        rowLabels.Add NewChatLabel(CStr(items(i)), textLeft, _
                                   CLng(colors(LBound(colors) + k)), (boldFirst And k = 0), True)
    Next i

    rows.Add rowLabels

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT

End Sub

' 표 열 맞춤: 열마다 가장 넓은 폭 + 간격
Private Sub AlignTable( _
    ByVal rows As Collection, _
    ByVal startX As Single, _
    ByVal rightAlign As Variant)

    Const COL_GAP As Single = 10

    Dim rowLabels As Collection
    Dim lbl As MSForms.Label
    Dim maxW() As Single
    Dim colX() As Single
    Dim colCount As Long
    Dim k As Long

    If rows.Count = 0 Then Exit Sub

    colCount = rows(1).Count
    ReDim maxW(0 To colCount - 1)
    ReDim colX(0 To colCount - 1)

    For Each rowLabels In rows
        For k = 0 To colCount - 1
            Set lbl = rowLabels(k + 1)
            If lbl.Width > maxW(k) Then maxW(k) = lbl.Width
        Next k
    Next rowLabels

    colX(0) = startX
    For k = 1 To colCount - 1
        colX(k) = colX(k - 1) + maxW(k - 1) + COL_GAP
    Next k

    For Each rowLabels In rows
        For k = 0 To colCount - 1
            Set lbl = rowLabels(k + 1)
            If rightAlign(LBound(rightAlign) + k) Then
                lbl.Left = colX(k) + maxW(k) - lbl.Width
            Else
                lbl.Left = colX(k)
            End If
        Next k
    Next rowLabels

End Sub

' 표 배경 띠 / 구분선 (카드 안쪽 폭)
Private Sub AddTableBand( _
    ByVal namePrefix As String, _
    ByVal leftPos As Single, _
    ByVal bandHeight As Single, _
    ByVal backColor As Long)

    Dim band As MSForms.Label

    mLabelCount = mLabelCount + 1
    Set band = mHistory.Controls.Add("Forms.Label.1", namePrefix & mLabelCount)

    With band
        .Left = leftPos
        .Top = mContentHeight
        .Width = mHistory.InsideWidth - 20 - leftPos
        .Height = bandHeight
        .Caption = ""
        .BackStyle = fmBackStyleOpaque
        .backColor = backColor
        .BorderStyle = fmBorderStyleNone
    End With

End Sub

' ---------------------------------------------------------
' 입고완료 PO 1줄: [12월 매출] PO 1000000002 | 224 EA | 11/26(목) A센터
' ---------------------------------------------------------
Private Sub AddCompletedPOLine( _
    ByVal dataRow As Long, _
    ByVal modelName As String, _
    ByVal lineLabels As Collection)

    Dim poNo As String
    Dim parts As Variant

    poNo = ChatText(gInboundData(dataRow, 3))
    parts = Split(LastInboundText(poNo, modelName, dataRow), vbTab)

    AddItemsLine mIndent, _
        Array("[" & planText(dataRow) & "] PO " & poNo, _
              ChatQuantityText(gInboundData(dataRow, 7)), _
              parts(0) & " " & parts(1)), _
        Array(CLR_GRAY, CLR_GRAY, CLR_GRAY), 0, lineLabels

End Sub

' 마지막 물류 입고일과 센터 ("11/26(목)" & vbTab & "A센터")
Private Function LastInboundText( _
    ByVal poNo As String, _
    ByVal modelName As String, _
    ByVal dataRow As Long) As String

    Dim transferRow As Variant
    Dim transferDate As Date
    Dim lastDate As Date
    Dim centers As String
    Dim centerName As String
    Dim stage As Long
    Dim stageDate As Date
    Dim found As Boolean

    On Error GoTo Fallback

    If IsArray(gTransferData) Then

        For Each transferRow In GetTransferRowsFromCache(poNo, modelName)

            If TryGetChatTransferDate(gTransferData(transferRow, 1), transferDate) Then

                centerName = ChatText(gTransferData(transferRow, 2))

                If Not found Or transferDate > lastDate Then
                    lastDate = transferDate
                    centers = centerName
                    found = True
                ElseIf transferDate = lastDate Then
                    If InStr(1, ", " & centers & ", ", ", " & centerName & ", ") = 0 Then
                        centers = centers & ", " & centerName
                    End If
                End If

            End If

        Next transferRow

    End If

    If found Then
        LastInboundText = InboundDateLabel(lastDate) & vbTab & centers
        Exit Function
    End If

Fallback:

    ' 이송 기록이 없으면 입고 일정의 마지막 물류 입고일
    For stage = 3 To 1 Step -1
        If TryGetChatTransferDate(gInboundData(dataRow, 9 + (stage - 1) * 3 + 2), stageDate) Then
            LastInboundText = InboundDateLabel(stageDate) & vbTab & "센터 정보 없음"
            Exit Function
        End If
    Next stage

    LastInboundText = "입고일 없음" & vbTab & "-"

End Function

' ---------------------------------------------------------
' 출력 도우미
' ---------------------------------------------------------
' 항목을 " | "로 이어 한 줄 출력. 두 번째 항목의 시작 위치를 돌려줌 (다음 줄 정렬용)
' boldCount: 앞에서부터 굵게 표시할 항목 수
Private Function AddItemsLine( _
    ByVal leftPos As Single, _
    ByVal items As Variant, _
    ByVal colors As Variant, _
    ByVal boldCount As Long, _
    Optional ByVal outLabels As Collection) As Single

    Const SEP_GAP As Single = 5

    Dim lbl As MSForms.Label
    Dim sep As MSForms.Label
    Dim x As Single
    Dim i As Long
    Dim k As Long

    x = leftPos
    AddItemsLine = leftPos

    For i = LBound(items) To UBound(items)

        k = i - LBound(items)

        If k > 0 Then
            Set sep = NewChatLabel("|", x + SEP_GAP, CLR_SEP, False, True)
            x = sep.Left + sep.Width + SEP_GAP
            If Not outLabels Is Nothing Then outLabels.Add sep
        End If

        Set lbl = NewChatLabel(CStr(items(i)), x, _
                               CLng(colors(LBound(colors) + k)), (k < boldCount), True)

        If Not outLabels Is Nothing Then outLabels.Add lbl
        If k = 1 Then AddItemsLine = lbl.Left

        x = lbl.Left + lbl.Width

    Next i

    mContentHeight = mContentHeight + CHAT_LINE_HEIGHT

End Function

' 여러 줄을 표처럼 열 맞춤
'   lines: 줄마다 [항목, |, 항목, |, 항목 ...] 라벨 Collection
'   rightAlign: 열마다 오른쪽 정렬 여부 (예: Array(False, True, False))
Private Sub AlignColumns(ByVal lines As Collection, ByVal rightAlign As Variant)

    Const SEP_GAP As Single = 5

    Dim ln As Collection
    Dim lbl As MSForms.Label
    Dim sep As MSForms.Label
    Dim maxW() As Single
    Dim colCount As Long
    Dim lineCols As Long
    Dim k As Long
    Dim x As Single
    Dim alignRight As Boolean

    If lines.Count = 0 Then Exit Sub

    ' 가장 항목이 많은 줄 기준 열 수
    For Each ln In lines
        lineCols = (ln.Count + 1) \ 2
        If lineCols > colCount Then colCount = lineCols
    Next ln

    ReDim maxW(0 To colCount - 1)

    ' 열마다 가장 넓은 폭
    For Each ln In lines
        For k = 0 To (ln.Count + 1) \ 2 - 1
            Set lbl = ln(2 * k + 1)
            If lbl.Width > maxW(k) Then maxW(k) = lbl.Width
        Next k
    Next ln

    ' 같은 폭으로 다시 배치
    For Each ln In lines

        x = ln(1).Left

        For k = 0 To (ln.Count + 1) \ 2 - 1

            If k > 0 Then
                Set sep = ln(2 * k)
                sep.Left = x + SEP_GAP
                x = sep.Left + sep.Width + SEP_GAP

                ' 첫 항목이 빈 줄(이어지는 줄)은 첫 | 를 숨김
                If k = 1 And ln(1).Caption = "" Then sep.Visible = False
            End If

            Set lbl = ln(2 * k + 1)

            alignRight = False
            If k <= UBound(rightAlign) - LBound(rightAlign) Then
                alignRight = rightAlign(LBound(rightAlign) + k)
            End If

            If alignRight Then
                lbl.Left = x + maxW(k) - lbl.Width
            Else
                lbl.Left = x
            End If

            x = x + maxW(k)

        Next k

    Next ln

End Sub

' 항목별 글자색: "미정"이 들어간 항목은 빨간색, 나머지는 기본색
Private Function ItemColors(ByVal items As Variant) As Variant

    Dim result() As Variant
    Dim i As Long

    ReDim result(LBound(items) To UBound(items))

    For i = LBound(items) To UBound(items)
        If InStr(1, CStr(items(i)), "미정") > 0 Then
            result(i) = CLR_RED
        Else
            result(i) = CLR_DARK
        End If
    Next i

    ItemColors = result

End Function

' 배열 앞에 항목 하나 추가
Private Function PrependItem(ByVal firstItem As String, ByVal items As Variant) As Variant

    Dim result() As Variant
    Dim i As Long

    ReDim result(0 To UBound(items) - LBound(items) + 1)

    result(0) = firstItem

    For i = LBound(items) To UBound(items)
        result(i - LBound(items) + 1) = items(i)
    Next i

    PrependItem = result

End Function

' 얇은 구분선
Private Sub AddDivider()

    Dim lbl As MSForms.Label

    mLabelCount = mLabelCount + 1
    Set lbl = mHistory.Controls.Add("Forms.Label.1", "lblDivider" & mLabelCount)

    With lbl
        .Left = mIndent
        .Top = mContentHeight + 5
        .Width = mHistory.InsideWidth - mIndent - 16
        .Height = 1
        .Caption = ""
        .BackStyle = fmBackStyleOpaque
        .backColor = CLR_BUBBLE_LINE
        .BorderStyle = fmBorderStyleNone
    End With

    mContentHeight = mContentHeight + 11

End Sub

'  매출계획 표시 ("12월 매출", "27년 01월", 프로젝트명 그대로)
Private Function planText(ByVal dataRow As Long) As String

    Dim s As String

    s = ChatText(gInboundData(dataRow, 5))

    If s = "미정" Then s = "매출계획 미정"

    planText = s

End Function

' =========================================================
' PO + 모델명 기준 입고 차수별 이송 내역 (날짜 + 센터별 합계, 날짜순)
' 항목은 vbTab으로 구분: "01/08(목)" vbTab "A센터" vbTab "2,280 EA" vbTab "20260108"
' (마지막 yyyymmdd는 자연어 기간 검색용)
' 입고일이 없으면 "미정" 한 개
' =========================================================
Private Function StageInboundEntries( _
    ByVal poNo As String, _
    ByVal modelName As String, _
    ByVal dataRow As Long, _
    ByVal stage As Long) As Collection

    Dim result As New Collection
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

    Set StageInboundEntries = result

    On Error GoTo ErrorHandler

    ' 현재 입고 차수의 물류 입고일
    stageCol = 9 + (stage - 1) * 3

    If Not TryGetChatTransferDate( _
        gInboundData(dataRow, stageCol + 2), stageStartDate) Then

        result.Add "미정"
        Exit Function

    End If

    If Not IsArray(gTransferData) Then
        result.Add InboundDateLabel(stageStartDate) & vbTab & "이송 자료 없음" & vbTab & "" & _
                   vbTab & Format$(stageStartDate, "yyyymmdd")
        Exit Function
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
        result.Add InboundDateLabel(stageStartDate) & vbTab & "이송 내역 없음" & vbTab & "" & _
                   vbTab & Format$(stageStartDate, "yyyymmdd")
        Exit Function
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

    For i = LBound(keys) To UBound(keys)

        groupInfo = dict(CStr(keys(i)))

        result.Add CStr(groupInfo(0)) & vbTab & CStr(groupInfo(1)) & vbTab & _
                   QuantityText(CDbl(groupInfo(2))) & vbTab & Left$(CStr(keys(i)), 8)

    Next i

    Exit Function

ErrorHandler:

    result.Add "이송 내역 조회 오류: " & Err.Description

End Function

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
    Dim M As Long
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
        M = CLng(Mid$(digits, 5, 2))
        d = CLng(Right$(digits, 2))
        dt = DateSerial(Y, M, d)

        If Year(dt) = Y And Month(dt) = M And Day(dt) = d Then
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

        M = Val(Left$(s, 2))
        d = Val(Right$(s, 2))
        dt = DateSerial(Year(Date), M, d)

        TryGetChatTransferDate = (Month(dt) = M And Day(dt) = d)

    End If

    Exit Function

InvalidDate:

    TryGetChatTransferDate = False

End Function

Private Function ChatQuantityText(ByVal v As Variant) As String

    Dim s As String

    s = Replace$(SafeCacheText(v), ",", "")

    If IsNumeric(s) Then
        ChatQuantityText = QuantityText(CDbl(s))
    Else
        ChatQuantityText = "미정"
    End If

End Function

' 2400 → "2,400 EA", 12.5 → "12.5 EA" (정수 뒤에 점이 붙지 않게)
Private Function QuantityText(ByVal n As Double) As String

    If n = Fix(n) Then
        QuantityText = Format$(n, "#,##0") & " EA"
    Else
        QuantityText = Format$(n, "#,##0.##") & " EA"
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

    ' 모델코드가 아니면 영업 명칭으로 찾기 (예: "제습" → "제습기 20리터 · MODEL-002")
    If mList.ListCount = 0 Then
        For Each modelName In NLSuggest(keyword)
            mList.AddItem CStr(modelName)
        Next modelName
    End If

    mList.Visible = (mList.ListCount > 0)

End Sub

Public Sub SelectChatSuggestion(ByVal selectedModel As String)

    mUpdatingSuggestions = True

    ' "제습기 20리터 · MODEL-002" → 모델코드만
    If InStr(1, selectedModel, " " & ChrW(183) & " ") > 0 Then
        selectedModel = Mid$(selectedModel, InStrRev(selectedModel, " " & ChrW(183) & " ") + 3)
    End If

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

    If Not mFormReady Or mResizing Then Exit Sub

    On Error GoTo ResizeExit

    mResizing = True

    ' 최소 크기 제한
    If Me.InsideWidth < MIN_CHAT_WIDTH Then
        Me.Width = MIN_CHAT_WIDTH + (Me.Width - Me.InsideWidth)
    End If

    If Me.InsideHeight < MIN_CHAT_HEIGHT Then
        Me.Height = MIN_CHAT_HEIGHT + (Me.Height - Me.InsideHeight)
    End If

    LayoutChat

ResizeExit:

    mResizing = False

End Sub

' 창 크기에 맞춰 모든 컨트롤 배치 (처음 열 때 + 크기 변경 시)
Private Sub LayoutChat()

    Const M As Single = 12        ' 바깥 여백
    Const GAP As Single = 8       ' 컨트롤 사이 간격
    Const BTN_H As Single = 32

    Dim w As Single
    Dim h As Single
    Dim inputTop As Single
    Dim resetTop As Single

    w = Me.InsideWidth
    h = Me.InsideHeight

    inputTop = h - M - BTN_H
    resetTop = inputTop - GAP - BTN_H

    Me.Controls("lblHeader").Width = w
    Me.Controls("lblHeaderLine").Width = w
    Me.Controls("lblHeaderTop").Width = w

    With mHistory
        .Left = M
        .Top = HEADER_HEIGHT + GAP
        .Width = w - 2 * M
        .Height = resetTop - GAP - .Top
    End With

    With Me.Controls("btnReset")
        .Left = M
        .Top = resetTop
    End With

    With Me.Controls("btnSend")
        .Top = inputTop
        .Left = w - M - .Width
    End With

    With mInput
        .Left = M
        .Top = inputTop
        .Width = Me.Controls("btnSend").Left - GAP - M
    End With

    With mList
        .Left = mInput.Left
        .Width = mInput.Width
        .Top = inputTop - .Height
    End With

    ResizeChatMessages
    UpdateChatScroll

End Sub

Private Sub ResizeChatMessages()

    Dim ctl As Object

    For Each ctl In mHistory.Controls

        If TypeName(ctl) = "Label" Then

            If Left$(ctl.Name, 13) = "lblUserBubble" Then
                ' 내 말풍선: 오른쪽 끝에 붙이고 글자도 함께 이동
                ctl.Left = mHistory.InsideWidth - 8 - ctl.Width
                mHistory.Controls("lblUserText" & Mid$(ctl.Name, 14)).Left = ctl.Left + 10

            ElseIf Left$(ctl.Name, 11) = "lblUserText" Then
                ' 위에서 말풍선과 함께 이동

            ElseIf Left$(ctl.Name, 8) = "lblRight" Then
                ' 카드 제목 오른쪽 수량
                ctl.Left = mHistory.InsideWidth - 22 - ctl.Width

            ElseIf Left$(ctl.Name, 6) = "lblTbl" Then
                ' 표 머리글 띠 / 차수 구분선
                ctl.Width = mHistory.InsideWidth - 20 - ctl.Left

            ElseIf Left$(ctl.Name, 9) = "lblBubble" Then
                ' 말풍선 배경
                ctl.Width = mHistory.InsideWidth - ctl.Left - 8
            ElseIf Not ctl.AutoSize Then
                ' 한 줄 글자 ("항목 : 값"처럼 글자에 맞춘 라벨은 제외)
                ctl.Width = mHistory.InsideWidth - ctl.Left - 16
            End If

        End If

    Next ctl

End Sub

