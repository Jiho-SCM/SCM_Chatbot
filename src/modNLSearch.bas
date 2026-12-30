Attribute VB_Name = "modNLSearch"
Option Explicit

' =========================================================
' 자연어 검색: 영업 명칭 / 기간 / 물류센터 → 모델코드
'
'   시트 "자연어사전"  : A 채널 | B Model | C 자연어(직원이 입력하는 말) | D 명칭(화면 표시)
'                        C·D열은 " or " 또는 쉼표로 여러 개 적을 수 있음
'   시트 "자연어동의어": A 표준어 | B 같은 말(쉼표로 구분)
'
'   예) "할인점 6평"               → MODEL-101
'       "제습기 20리터 언제 와?"   → MODEL-106
'       "냉난방 16평"              → MODEL-102
'       "다음주 A센터 입고"        → 기간 + 센터 입고 목록
'
'   사전·동의어 시트를 고친 뒤에는 챗봇의 [대화 초기화]를 누르면 다시 읽습니다.
' =========================================================

Public Const NL_DICT_SHEET As String = "자연어사전"
Public Const NL_SYN_SHEET As String = "자연어동의어"

Private mLoaded As Boolean

' 사전 항목 (C열 자연어 1개 = 항목 1개)
Private mEntModel() As String
Private mEntChannel() As String
Private mEntKeys() As String        ' C열 단어   "|냉난방|"
Private mEntNums() As String        ' C열 숫자   "|16평|"
Private mEntAllowK() As String      ' C+D열 단어 (질문에 있어도 되는 말) "|냉난방|벽걸이|"
Private mEntAllowN() As String      ' C+D열 숫자
Private mEntCount As Long

' 찾을 말 → 표준어 (긴 말부터 검사)
Private mPatterns() As String
Private mCanon() As String
Private mPatCount As Long

Private mVocab As Object            ' 표준어 목록 (오타 보정용)
Private mJoinBase As Object         ' 묶은 말 → 앞 단어 (창문형r → 창문형)
Private mIgnore As Object           ' 검색에서 뺄 말 (동의어 시트의 "(무시)" 줄: 에어컨 …)
Private mChannels As Object         ' 채널 단어 (유통, 특판 …)
Private mNameOf As Object           ' 모델 → 첫 명칭
Private mCenters As Object          ' 센터 별칭 → 센터명


' =========================================================
' 1. 사전 읽기
' =========================================================
Public Sub NLReset()

    mLoaded = False
    Set mCenters = Nothing

End Sub


Public Function NLEnsure() As Boolean

    If Not mLoaded Then NLLoad

    NLEnsure = mLoaded

End Function


Private Sub NLLoad()

    Dim pat As Object
    Dim data As Variant
    Dim r As Long
    Dim canon As String
    Dim word As Variant
    Dim aliasText As Variant
    Dim token As Variant
    Dim modelName As String
    Dim keys As String
    Dim nums As String
    Dim leftover As String
    Dim ch As Variant
    Dim allowK As String
    Dim allowN As String
    Dim srcAliases As Collection

    On Error GoTo Fail

    mLoaded = False
    mEntCount = 0
    mPatCount = 0

    Set pat = NewDict()
    Set mVocab = NewDict()
    Set mChannels = NewDict()
    Set mNameOf = NewDict()
    Set mJoinBase = NewDict()
    Set mIgnore = NewDict()
    mIgnore("에어컨") = True                ' 기본으로 빼는 말
    mIgnore("에어콘") = True

    ' 1) 동의어
    data = ReadSheetBlock(NL_SYN_SHEET, 2)

    If IsArray(data) Then
        For r = 2 To UBound(data, 1)
            canon = NormText(SafeCacheText(data(r, 1)))
            If canon = "무시" Then
                ' "(무시)" 줄: 같은 말 칸의 단어는 검색에서 뺌
                For Each word In Split(SafeCacheText(data(r, 2)), ",")
                    If NormText(CStr(word)) <> vbNullString Then mIgnore(NormText(CStr(word))) = True
                Next word
                canon = vbNullString
            End If
            If canon <> vbNullString Then
                AddPattern pat, canon, canon
                For Each word In Split(SafeCacheText(data(r, 2)), ",")
                    AddPattern pat, NormText(CStr(word)), canon
                Next word
            End If
        Next r
    End If

    ' 2) 사전 C·D열의 단어를 찾을 말에 추가
    data = ReadSheetBlock(NL_DICT_SHEET, 4)
    If Not IsArray(data) Then GoTo Fail

    For r = 2 To UBound(data, 1)

        For Each ch In Split(SafeCacheText(data(r, 1)), "/")
            If NormText(CStr(ch)) <> vbNullString Then mChannels(NormText(CStr(ch))) = True
        Next ch

        For Each aliasText In CellAliases(data, r, 3)
            AddAliasWords pat, CStr(aliasText)
        Next aliasText

        For Each aliasText In CellAliases(data, r, 4)
            AddAliasWords pat, CStr(aliasText)
        Next aliasText

    Next r

    BuildPatternArrays pat

    ' 3) 사전 항목 만들기
    ReDim mEntModel(1 To 16)
    ReDim mEntChannel(1 To 16)
    ReDim mEntKeys(1 To 16)
    ReDim mEntNums(1 To 16)
    ReDim mEntAllowK(1 To 16)
    ReDim mEntAllowN(1 To 16)

    For r = 2 To UBound(data, 1)

        modelName = SafeCacheText(data(r, 2))

        If modelName <> vbNullString Then

            ' C·D열 전체 단어·숫자 = 질문에 있어도 되는 말
            allowK = "|"
            allowN = "|"

            For Each aliasText In CellAliases(data, r, 3)
                ExtractFeatures NormText(PreText(CStr(aliasText))), keys, nums, leftover
                allowK = SetUnion(allowK, keys)
                allowN = SetUnion(allowN, nums)
            Next aliasText

            For Each aliasText In CellAliases(data, r, 4)
                ExtractFeatures NormText(PreText(CStr(aliasText))), keys, nums, leftover
                allowK = SetUnion(allowK, keys)
                allowN = SetUnion(allowN, nums)
            Next aliasText

            ' C열 자연어마다 항목 1개 (C열이 비어 있으면 D열 명칭으로)
            Set srcAliases = CellAliases(data, r, 3)
            If srcAliases.Count = 0 Then Set srcAliases = CellAliases(data, r, 4)

            For Each aliasText In srcAliases

                ExtractFeatures NormText(PreText(CStr(aliasText))), keys, nums, leftover

                If keys <> "|" Or nums <> "|" Then

                    mEntCount = mEntCount + 1

                    If mEntCount > UBound(mEntModel) Then
                        ReDim Preserve mEntModel(1 To mEntCount * 2)
                        ReDim Preserve mEntChannel(1 To mEntCount * 2)
                        ReDim Preserve mEntKeys(1 To mEntCount * 2)
                        ReDim Preserve mEntNums(1 To mEntCount * 2)
                        ReDim Preserve mEntAllowK(1 To mEntCount * 2)
                        ReDim Preserve mEntAllowN(1 To mEntCount * 2)
                    End If

                    mEntModel(mEntCount) = modelName
                    mEntChannel(mEntCount) = NormText(SafeCacheText(data(r, 1)))
                    mEntKeys(mEntCount) = keys
                    mEntNums(mEntCount) = nums
                    mEntAllowK(mEntCount) = allowK
                    mEntAllowN(mEntCount) = allowN

                End If

            Next aliasText

            ' 화면 표시 이름: D열 명칭 → 없으면 C열 자연어
            If Not mNameOf.Exists(modelName) Then
                Set srcAliases = CellAliases(data, r, 4)
                If srcAliases.Count = 0 Then Set srcAliases = CellAliases(data, r, 3)
                If srcAliases.Count > 0 Then mNameOf.Add modelName, CStr(srcAliases(1))
            End If

        End If

    Next r

    mLoaded = (mEntCount > 0)
    Exit Sub

Fail:

    mLoaded = False

End Sub


' 한 칸의 표현들 (" or " 또는 쉼표로 여러 개)
Private Function CellAliases(ByVal data As Variant, ByVal r As Long, ByVal c As Long) As Collection

    Dim result As New Collection
    Dim s As Variant

    Set CellAliases = result

    If UBound(data, 2) < c Then Exit Function

    For Each s In Split(Replace$(Replace$(SafeCacheText(data(r, c)), " OR ", ","), " or ", ","), ",")
        If Trim$(CStr(s)) <> vbNullString Then result.Add Trim$(CStr(s))
    Next s

End Function


' 표현의 단어를 찾을 말에 추가 (이미 동의어로 등록된 말은 그대로)
' 한 글자 영문은 앞 단어와 묶음: "창문형 R" → 창문형r (o, r 같은 글자가 아무 데나 걸리지 않게)
Private Sub AddAliasWords(ByVal pat As Object, ByVal aliasText As String)

    Dim token As Variant
    Dim word As String
    Dim prevWord As String

    For Each token In Split(PreText(aliasText), " ")

        word = NormText(CStr(token))

        If mIgnore.Exists(word) Then
            prevWord = vbNullString
        ElseIf word Like "[a-z]" Then
            If prevWord <> vbNullString Then
                If Not pat.Exists(prevWord & word) Then AddPattern pat, prevWord & word, prevWord & word
                mJoinBase(prevWord & word) = pat(prevWord)
            End If
            prevWord = vbNullString
        ElseIf IsWordToken(CStr(token)) Then
            If Not pat.Exists(word) Then AddPattern pat, word, word
            prevWord = word
        Else
            prevWord = vbNullString
        End If

    Next token

End Sub


' "(구)8평", "구 8평" → "구형 8평" (구형·신형 구분)
Private Function PreText(ByVal s As String) As String

    Dim re As Object

    s = Replace$(s, "(구)", " 구형 ")
    s = Replace$(s, "[구]", " 구형 ")

    Set re = CreateObject("VBScript.RegExp")
    re.Global = True

    ' 영문 2글자 이상 + 한글은 띄움: PA냉방 → PA 냉방 (M시리즈처럼 한 글자는 그대로)
    re.Pattern = "([A-Za-z]{2,})([가-힣])"
    s = re.Replace(s, "$1 $2")

    re.Pattern = "(^|\s)구(?=\s|\d)"
    s = re.Replace(s, "$1구형 ")

    PreText = s

End Function


' 명칭 단어 중 "찾을 말"이 되는 것: 숫자가 없는 단어, "1등급" 같은 등급 표현
Private Function IsWordToken(ByVal token As String) As Boolean

    Dim t As String

    t = NormText(token)
    If t = vbNullString Then Exit Function

    If Not HasDigit(t) Then
        IsWordToken = True
    ElseIf t Like "#등급" Or t Like "##등급" Or t Like "#way" Then
        IsWordToken = True                  ' 1등급, 4way, 1way
    End If

End Function


Private Sub AddPattern(ByVal pat As Object, ByVal word As String, ByVal canon As String)

    If word = vbNullString Then Exit Sub

    pat(word) = canon
    mVocab(canon) = True

End Sub


' 찾을 말을 길이 내림차순 배열로
Private Sub BuildPatternArrays(ByVal pat As Object)

    Dim k As Variant
    Dim i As Long
    Dim j As Long
    Dim tmp As String

    mPatCount = pat.Count
    If mPatCount = 0 Then Exit Sub

    ReDim mPatterns(1 To mPatCount)
    ReDim mCanon(1 To mPatCount)

    i = 0
    For Each k In pat.keys
        i = i + 1
        mPatterns(i) = CStr(k)
        mCanon(i) = CStr(pat(k))
    Next k

    For i = 1 To mPatCount - 1
        For j = i + 1 To mPatCount
            If Len(mPatterns(j)) > Len(mPatterns(i)) Then
                tmp = mPatterns(i): mPatterns(i) = mPatterns(j): mPatterns(j) = tmp
                tmp = mCanon(i): mCanon(i) = mCanon(j): mCanon(j) = tmp
            End If
        Next j
    Next i

End Sub


' =========================================================
' 2. 질문 해석
'   돌려주는 Dictionary
'     models     : 모델코드 Collection (잘 맞는 순서)
'     best       : 가장 잘 맞는 모델 수 (models 앞쪽)
'     hasProduct : 제품 조건(단어·숫자·모델코드)이 있는지
'     hasPeriod, pStart, pEnd, pLabel : 기간
'     center     : 물류센터 이름 (없으면 "")
'     terms      : 알아들은 조건 요약 (예: "제습기 · 20")
'     relaxed    : 숫자까지 맞는 모델이 없어 단어만으로 찾았는지
' =========================================================
Public Function NLParse(ByVal question As String) As Object

    Dim r As Object
    Dim t As String
    Dim codeModels As Collection
    Dim pStart As Date
    Dim pEnd As Date
    Dim pLabel As String
    Dim centerName As String
    Dim channel As String
    Dim keys As String
    Dim nums As String
    Dim leftover As String

    Set r = NewDict()
    Set r("models") = New Collection
    r("best") = 0
    r("hasProduct") = False
    r("hasPeriod") = False
    r("center") = ""
    r("terms") = ""
    r("relaxed") = False

    NLEnsure

    ' 1) 모델코드 (전체 또는 앞부분)
    t = NormText(PreText(question))
    Set codeModels = FindCodesInText(question, t)

    ' 2) 기간
    If ParsePeriod(t, pStart, pEnd, pLabel) Then
        r("hasPeriod") = True
        r("pStart") = pStart
        r("pEnd") = pEnd
        r("pLabel") = pLabel
    End If

    ' 3) 물류센터
    centerName = FindCenter(t)
    r("center") = centerName

    If codeModels.Count > 0 Then
        Set r("models") = codeModels
        r("best") = IIf(codeModels.Count <= 3, codeModels.Count, 0)
        r("hasProduct") = True
        r("terms") = "모델코드"
        Set NLParse = r
        Exit Function
    End If

    If Not mLoaded Then
        Set NLParse = r
        Exit Function
    End If

    ' 4) 채널
    channel = FindChannel(t)

    ' 5) 제품 단어·숫자
    ExtractFeatures t, keys, nums, leftover
    keys = AddFuzzyKeys(keys, leftover)

    If keys <> "|" Or nums <> "|" Or channel <> vbNullString Then
        r("hasProduct") = True
        r("terms") = TermsText(keys, nums)
        If channel <> vbNullString Then r("terms") = channel & " · " & r("terms")
        MatchEntries keys, nums, channel, r

        ' 숫자까지 맞는 모델이 없으면 단어만으로 비슷한 모델
        If r("models").Count = 0 And keys <> "|" And nums <> "|" Then
            MatchEntries keys, "|", channel, r
            If r("models").Count > 0 Then
                r("relaxed") = True
                r("best") = 0
            End If
        End If
    End If

    Set NLParse = r

End Function


' 사전 항목과 맞추기: 질문의 단어·숫자를 모두 가진 항목만, 덜 붙은 항목이 앞으로
Private Sub MatchEntries( _
    ByVal qKeys As String, _
    ByVal qNums As String, _
    ByVal channel As String, _
    ByVal r As Object)

    Dim bestOf As Object
    Dim order As Object
    Dim e As Long
    Dim extra As Long
    Dim modelName As String
    Dim names() As String
    Dim scores() As Long
    Dim ranks() As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim tmpS As String
    Dim tmpL As Long
    Dim result As New Collection
    Dim bestScore As Long
    Dim bestCount As Long
    Dim e2 As Variant

    Set bestOf = NewDict()
    Set order = NewDict()

    For e = 1 To mEntCount

        If SetSubset(qKeys, mEntAllowK(e)) And NumSubset(qNums, mEntAllowN(e)) Then

            If channel = vbNullString Or InStr(1, mEntChannel(e), channel, vbBinaryCompare) > 0 Then

                modelName = mEntModel(e)

                ' C열 자연어 중 질문에 없는 단어·숫자 수 (적을수록 정확)
                extra = MissingKeys(mEntKeys(e), qKeys) + MissingNums(mEntNums(e), qNums)

                If Not bestOf.Exists(modelName) Then
                    bestOf.Add modelName, extra
                    ' 같은 점수면 입고 일정에 있는 모델 → 사전 순서
                    order.Add modelName, e + IIf(ModelExistsInCache(modelName), 0, 100000)
                ElseIf extra < bestOf(modelName) Then
                    bestOf(modelName) = extra
                End If

            End If

        End If

    Next e

    n = bestOf.Count

    If n = 0 Then
        Set r("models") = result
        r("best") = 0
        Exit Sub
    End If

    ReDim names(1 To n)
    ReDim scores(1 To n)
    ReDim ranks(1 To n)

    i = 0
    For Each e2 In bestOf.keys
        i = i + 1
        names(i) = CStr(e2)
        scores(i) = bestOf(e2)
        ranks(i) = order(e2)
    Next e2

    ' 점수(덜 붙은 순) → 사전 순서
    For i = 1 To n - 1
        For j = i + 1 To n
            If scores(j) < scores(i) Or (scores(j) = scores(i) And ranks(j) < ranks(i)) Then
                tmpS = names(i): names(i) = names(j): names(j) = tmpS
                tmpL = scores(i): scores(i) = scores(j): scores(j) = tmpL
                tmpL = ranks(i): ranks(i) = ranks(j): ranks(j) = tmpL
            End If
        Next j
    Next i

    bestScore = scores(1)

    For i = 1 To n
        result.Add names(i)
        If scores(i) = bestScore Then bestCount = bestCount + 1
    Next i

    Set r("models") = result
    r("best") = bestCount

End Sub


' 단어 → 표준어, 남은 글자에서 숫자 추출
Private Sub ExtractFeatures( _
    ByVal normText As String, _
    ByRef keys As String, _
    ByRef nums As String, _
    ByRef leftover As String)

    Dim t As String
    Dim i As Long
    Dim re As Object
    Dim m As Object
    Dim v As String
    Dim u As String
    Dim w As Variant

    keys = "|"
    nums = "|"
    t = normText

    ' 에어컨처럼 검색에 의미 없는 말은 뺌
    If Not mIgnore Is Nothing Then
        For Each w In mIgnore.keys
            t = Replace$(t, CStr(w), " ")
        Next w
    End If

    For i = 1 To mPatCount
        If InStr(1, t, mPatterns(i), vbBinaryCompare) > 0 Then
            If InStr(1, keys, "|" & mCanon(i) & "|", vbBinaryCompare) = 0 Then
                keys = keys & mCanon(i) & "|"
            End If
            ' "창문형 R"이면 "창문형"도 들어 있는 것으로
            If Not mJoinBase Is Nothing Then
                If mJoinBase.Exists(mCanon(i)) Then
                    If InStr(1, keys, "|" & mJoinBase(mCanon(i)) & "|", vbBinaryCompare) = 0 Then
                        keys = keys & mJoinBase(mCanon(i)) & "|"
                    End If
                End If
            End If
            t = Replace$(t, mPatterns(i), " ")
        End If
    Next i

    Set re = CreateObject("VBScript.RegExp")
    re.Global = True

    ' 단위 통일: 20L·20ℓ → 20리터, 16평형 → 16평
    re.Pattern = "(\d+)(리터|ltr|l|" & ChrW(8467) & ")"
    t = re.Replace(t, "$1리터")
    re.Pattern = "(\d+)평형"
    t = re.Replace(t, "$1평")

    ' 2025년식·2026년형 → 25년, 26년
    re.Pattern = "20(\d\d)년"
    t = re.Replace(t, "$1년")

    ' 2차, 3개, 5대처럼 평형·용량이 아닌 숫자는 버림
    re.Pattern = "\d+(번째|차|개|대|건|번|시|분)"
    t = re.Replace(t, " ")

    ' 숫자 + 단위 (24+6평 → 24평, 6평 / 25년식 → 25년 / 단위가 없으면 숫자만)
    re.Pattern = "(\d+)(?:\+(\d+))?(평|리터|년)?"

    For Each m In re.Execute(t)
        u = m.SubMatches(2) & ""
        v = CStr(CDbl(m.SubMatches(0))) & u          ' 0161 → 161 (앞자리 0 제거)
        If InStr(1, nums, "|" & v & "|", vbBinaryCompare) = 0 Then nums = nums & v & "|"
        If Len(m.SubMatches(1) & "") > 0 Then
            v = CStr(CDbl(m.SubMatches(1))) & u
            If InStr(1, nums, "|" & v & "|", vbBinaryCompare) = 0 Then nums = nums & v & "|"
        End If
    Next m

    leftover = re.Replace(t, " ")

End Sub


' 오타 보정: 남은 글자 중 표준어와 한 글자만 다른 부분 (3글자 이상 단어만)
Private Function AddFuzzyKeys(ByVal keys As String, ByVal leftover As String) As String

    Dim run As Variant
    Dim w As Variant
    Dim s As String
    Dim wl As Long
    Dim L As Long
    Dim p As Long

    AddFuzzyKeys = keys

    For Each run In Split(leftover, " ")

        s = CStr(run)

        If Len(s) >= 3 Then

            For Each w In mVocab.keys

                wl = Len(CStr(w))

                If wl >= 3 And Not HasDigit(CStr(w)) Then

                    If InStr(1, AddFuzzyKeys, "|" & w & "|", vbBinaryCompare) = 0 Then

                        For L = wl - 1 To wl + 1
                            If L >= 2 And L <= Len(s) Then
                                For p = 1 To Len(s) - L + 1
                                    If EditDistance(Mid$(s, p, L), CStr(w)) <= 1 Then
                                        AddFuzzyKeys = AddFuzzyKeys & w & "|"
                                        GoTo NextWord
                                    End If
                                Next p
                            End If
                        Next L

                    End If

                End If
NextWord:
            Next w

        End If

    Next run

End Function


Private Function EditDistance(ByVal a As String, ByVal b As String) As Long

    Dim d() As Long
    Dim i As Long
    Dim j As Long
    Dim cost As Long
    Dim m As Long

    ReDim d(0 To Len(a), 0 To Len(b))

    For i = 0 To Len(a): d(i, 0) = i: Next i
    For j = 0 To Len(b): d(0, j) = j: Next j

    For i = 1 To Len(a)
        For j = 1 To Len(b)
            If Mid$(a, i, 1) = Mid$(b, j, 1) Then cost = 0 Else cost = 1
            m = d(i - 1, j) + 1
            If d(i, j - 1) + 1 < m Then m = d(i, j - 1) + 1
            If d(i - 1, j - 1) + cost < m Then m = d(i - 1, j - 1) + cost
            d(i, j) = m
        Next j
    Next i

    EditDistance = d(Len(a), Len(b))

End Function


' 질문 속 모델코드: 정확히 있으면 그 모델, 없으면 앞부분이 같은 모델들
Private Function FindCodesInText(ByVal question As String, ByRef t As String) As Collection

    Dim result As New Collection
    Dim re As Object
    Dim m As Object
    Dim code As String
    Dim found As Collection
    Dim x As Variant

    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "[A-Z(][A-Z0-9()\-]{4,}"

    For Each m In re.Execute(UCase$(question))

        code = m.Value

        If ModelExistsInCache(code) Or NLHasModel(code) Then
            result.Add NLModelCase(code)
            t = Replace$(t, NormText(code), " ")
        ElseIf HasDigit(code) Then
            Set found = FindModelsFromCache(code, 30)
            If found.Count > 0 Then
                For Each x In found
                    result.Add CStr(x)
                Next x
                t = Replace$(t, NormText(code), " ")
            ElseIf Len(code) >= 8 Then
                t = Replace$(t, NormText(code), " ")     ' 없는 모델코드: 숫자로 잘못 읽지 않게 지움
            End If
        End If

    Next m

    Set FindCodesInText = result

End Function


' =========================================================
' 3. 기간
' =========================================================
Private Function ParsePeriod( _
    ByRef t As String, _
    ByRef pStart As Date, _
    ByRef pEnd As Date, _
    ByRef pLabel As String) As Boolean

    Dim today As Date
    Dim monday As Date
    Dim re As Object
    Dim m As Object
    Dim mm As Long
    Dim dd As Long

    today = Date
    monday = today - Weekday(today, vbMonday) + 1

    ParsePeriod = True

    Select Case True

        Case TakeWord(t, "오늘")
            pStart = today: pEnd = today: pLabel = "오늘"

        Case TakeWord(t, "내일")
            pStart = today + 1: pEnd = today + 1: pLabel = "내일"

        Case TakeWord(t, "모레")
            pStart = today + 2: pEnd = today + 2: pLabel = "모레"

        Case TakeWord(t, "어제")
            pStart = today - 1: pEnd = today - 1: pLabel = "어제"

        Case TakeWord(t, "다음주"), TakeWord(t, "차주"), TakeWord(t, "담주")
            pStart = monday + 7: pEnd = monday + 13: pLabel = "다음 주"

        Case TakeWord(t, "지난주"), TakeWord(t, "저번주")
            pStart = monday - 7: pEnd = monday - 1: pLabel = "지난주"

        Case TakeWord(t, "이번주"), TakeWord(t, "금주")
            pStart = monday: pEnd = monday + 6: pLabel = "이번 주"

        Case TakeWord(t, "다음달"), TakeWord(t, "담달"), TakeWord(t, "익월")
            pStart = DateSerial(Year(today), Month(today) + 1, 1)
            pEnd = DateSerial(Year(today), Month(today) + 2, 0)
            pLabel = "다음 달"

        Case TakeWord(t, "지난달"), TakeWord(t, "저번달"), TakeWord(t, "전월")
            pStart = DateSerial(Year(today), Month(today) - 1, 1)
            pEnd = DateSerial(Year(today), Month(today), 0)
            pLabel = "지난달"

        Case TakeWord(t, "이번달"), TakeWord(t, "이달"), TakeWord(t, "금월")
            pStart = DateSerial(Year(today), Month(today), 1)
            pEnd = DateSerial(Year(today), Month(today) + 1, 0)
            pLabel = "이번 달"

        Case Else

            Set re = CreateObject("VBScript.RegExp")

            ' 12월 25일 / 12/25
            re.Pattern = "(\d{1,2})월(\d{1,2})일|(\d{1,2})/(\d{1,2})"
            If re.Test(t) Then
                Set m = re.Execute(t)(0)
                If m.SubMatches(0) <> "" Then
                    mm = CLng(m.SubMatches(0)): dd = CLng(m.SubMatches(1))
                Else
                    mm = CLng(m.SubMatches(2)): dd = CLng(m.SubMatches(3))
                End If
                If mm >= 1 And mm <= 12 And dd >= 1 And dd <= 31 Then
                    pStart = DateSerial(NearYear(mm), mm, dd)
                    pEnd = pStart
                    pLabel = MD(pStart)
                    t = Replace$(t, m.Value, " ")
                    Exit Function
                End If
            End If

            ' 12월
            re.Pattern = "(\d{1,2})월"
            If re.Test(t) Then
                Set m = re.Execute(t)(0)
                mm = CLng(m.SubMatches(0))
                If mm >= 1 And mm <= 12 Then
                    pStart = DateSerial(NearYear(mm), mm, 1)
                    pEnd = DateSerial(Year(pStart), mm + 1, 0)
                    pLabel = Year(pStart) & "년 " & mm & "월"
                    t = Replace$(t, m.Value, " ")
                    Exit Function
                End If
            End If

            ParsePeriod = False

    End Select

    If ParsePeriod And pStart <> pEnd And Len(pLabel) < 8 Then
        pLabel = pLabel & "(" & MD(pStart) & "~" & MD(pEnd) & ")"
    End If

End Function


' 12/25 (Format의 "/"는 지역 설정에 따라 "-"로 바뀌므로 직접 조립)
Private Function MD(ByVal d As Date) As String

    MD = Month(d) & "/" & Day(d)

End Function


' "1월"이라고만 하면 오늘과 가장 가까운 해 (12월에 "1월" → 다음 해 1월)
Private Function NearYear(ByVal mm As Long) As Long

    Dim y As Long
    Dim best As Long
    Dim bestGap As Double
    Dim gap As Double

    bestGap = 1E+30

    For y = Year(Date) - 1 To Year(Date) + 1
        gap = Abs(CDbl(DateSerial(y, mm, 15)) - CDbl(Date))
        If gap < bestGap Then bestGap = gap: best = y
    Next y

    NearYear = best

End Function


Private Function TakeWord(ByRef t As String, ByVal word As String) As Boolean

    If InStr(1, t, word, vbBinaryCompare) > 0 Then
        t = Replace$(t, word, " ")
        TakeWord = True
    End If

End Function


' =========================================================
' 4. 물류센터 / 채널
' =========================================================
Private Function FindCenter(ByRef t As String) As String

    Dim k As Variant
    Dim bestKey As String

    If mCenters Is Nothing Then BuildCenters
    If mCenters Is Nothing Then Exit Function

    For Each k In mCenters.keys
        If InStr(1, t, CStr(k), vbBinaryCompare) > 0 Then
            If Len(CStr(k)) > Len(bestKey) Then bestKey = CStr(k)
        End If
    Next k

    If bestKey <> vbNullString Then
        FindCenter = mCenters(bestKey)
        t = Replace$(t, bestKey, " ")
    End If

End Function


' 이송 정보 B열의 센터명으로 별칭 만들기 ("A센터" → A센터, A / "북부(1창고)" → 북부)
Private Sub BuildCenters()

    Dim i As Long
    Dim nm As String
    Dim a As String

    If Not IsArray(gTransferData) Then Exit Sub

    Set mCenters = NewDict()

    For i = 2 To UBound(gTransferData, 1)

        nm = SafeCacheText(gTransferData(i, 2))

        If nm <> vbNullString Then

            a = NormText(nm)
            If Len(a) >= 2 Then mCenters(a) = nm

            ' 괄호 앞부분만 + "센터"/"공장" 빼기
            '   북부(1창고) → 북부 / 남부공장 → 남부 / 중앙센터 → 중앙
            a = nm
            If InStr(1, a, "(") > 0 Then a = Left$(a, InStr(1, a, "(") - 1)
            a = NormText(a)
            a = Replace$(a, "물류센터", "")
            a = Replace$(a, "센터", "")
            a = Replace$(a, "공장", "")
            If Len(a) >= 2 Then
                If Not mCenters.Exists(a) Then mCenters(a) = nm
            End If

        End If

    Next i

End Sub


Private Function FindChannel(ByRef t As String) As String

    Dim k As Variant

    If mChannels Is Nothing Then Exit Function

    For Each k In mChannels.keys
        If Len(CStr(k)) >= 2 Then
            If InStr(1, t, CStr(k), vbBinaryCompare) > 0 Then
                FindChannel = CStr(k)
                t = Replace$(t, CStr(k), " ")
                Exit Function
            End If
        End If
    Next k

End Function


' =========================================================
' 5. 화면용 도우미
' =========================================================
' 사전에 있는 모델인지 (대소문자 무시)
Public Function NLHasModel(ByVal modelName As String) As Boolean

    Dim k As Variant

    If Not NLEnsure Then Exit Function

    For Each k In mNameOf.keys
        If StrComp(CStr(k), modelName, vbTextCompare) = 0 Then
            NLHasModel = True
            Exit Function
        End If
    Next k

End Function


' 사전에 적힌 대로의 모델코드 (없으면 그대로)
Private Function NLModelCase(ByVal modelName As String) As String

    Dim k As Variant

    NLModelCase = modelName
    If mNameOf Is Nothing Then Exit Function

    For Each k In mNameOf.keys
        If StrComp(CStr(k), modelName, vbTextCompare) = 0 Then
            NLModelCase = CStr(k)
            Exit Function
        End If
    Next k

End Function


' 모델의 영업 명칭 (사전에 없으면 "")
Public Function NLNameOf(ByVal modelName As String) As String

    If Not NLEnsure Then Exit Function

    If mNameOf.Exists(modelName) Then NLNameOf = mNameOf(modelName)

End Function


' 자동완성: 한글을 입력하면 명칭이 들어간 모델 ("제습기 20리터 · MODEL-106")
Public Function NLSuggest(ByVal keyword As String, Optional ByVal maxResults As Long = 15) As Collection

    Dim result As New Collection
    Dim k As String
    Dim m As Variant

    Set NLSuggest = result

    k = NormText(keyword)
    If k = vbNullString Or Not HasHangul(keyword) Then Exit Function
    If Not NLEnsure Then Exit Function

    For Each m In mNameOf.keys
        If InStr(1, NormText(mNameOf(m)), k, vbBinaryCompare) > 0 Then
            result.Add mNameOf(m) & " " & ChrW(183) & " " & CStr(m)
            If result.Count >= maxResults Then Exit For
        End If
    Next m

End Function


Private Function TermsText(ByVal keys As String, ByVal nums As String) As String

    Dim s As String

    s = Mid$(keys, 2)
    If nums <> "|" Then s = s & Mid$(nums, 2)
    If Right$(s, 1) = "|" Then s = Left$(s, Len(s) - 1)

    TermsText = Replace$(s, "|", " · ")

End Function


' =========================================================
' 6. 공통
' =========================================================
' 소문자, 공백·기호 제거 ("+", "/"는 남김: 24+6평, 12/25)
Public Function NormText(ByVal s As String) As String

    Dim ch As Variant

    s = LCase$(s)

    For Each ch In Array(" ", vbTab, ChrW(12288), ".", ",", "?", "!", "~", "'", """", "`", _
                         "(", ")", "[", "]", "-", "_", ":", ";", ChrW(183), ChrW(8230))
        s = Replace$(s, CStr(ch), "")
    Next ch

    NormText = s

End Function


Public Function HasHangul(ByVal s As String) As Boolean

    Dim i As Long
    Dim c As Long

    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        If c >= &HAC00& And c <= &HD7A3& Then
            HasHangul = True
            Exit Function
        End If
    Next i

End Function


Private Function HasDigit(ByVal s As String) As Boolean

    HasDigit = (s Like "*#*")

End Function


Private Function SetSubset(ByVal small As String, ByVal big As String) As Boolean

    Dim item As Variant

    SetSubset = True

    For Each item In Split(small, "|")
        If item <> vbNullString Then
            If InStr(1, big, "|" & item & "|", vbBinaryCompare) = 0 Then
                SetSubset = False
                Exit Function
            End If
        End If
    Next item

End Function


' 숫자 비교: 단위가 있으면 단위까지 같아야 하고, 단위가 없으면 평·리터·년 어느 쪽이든 인정
Private Function NumSubset(ByVal small As String, ByVal big As String) As Boolean

    Dim item As Variant
    Dim q As String

    NumSubset = True

    For Each item In Split(small, "|")
        q = CStr(item)
        If q <> vbNullString Then
            If InStr(1, big, "|" & q & "|", vbBinaryCompare) = 0 Then
                If HasHangul(q) Then
                    NumSubset = False
                    Exit Function
                ElseIf InStr(1, big, "|" & q & "평|", vbBinaryCompare) = 0 And _
                       InStr(1, big, "|" & q & "리터|", vbBinaryCompare) = 0 And _
                       InStr(1, big, "|" & q & "년|", vbBinaryCompare) = 0 Then
                    NumSubset = False
                    Exit Function
                End If
            End If
        End If
    Next item

End Function


' entry에 있는데 질문에 없는 단어 수
Private Function MissingKeys(ByVal entry As String, ByVal q As String) As Long

    Dim item As Variant

    For Each item In Split(entry, "|")
        If item <> vbNullString Then
            If InStr(1, q, "|" & item & "|", vbBinaryCompare) = 0 Then MissingKeys = MissingKeys + 1
        End If
    Next item

End Function


' entry에 있는데 질문에 없는 숫자 수 (질문이 "8"이면 "8평"도 있는 것으로 봄)
Private Function MissingNums(ByVal entry As String, ByVal q As String) As Long

    Dim item As Variant
    Dim n As String

    For Each item In Split(entry, "|")
        If item <> vbNullString Then
            n = Replace$(Replace$(Replace$(CStr(item), "평", ""), "리터", ""), "년", "")
            If InStr(1, q, "|" & item & "|", vbBinaryCompare) = 0 And _
               InStr(1, q, "|" & n & "|", vbBinaryCompare) = 0 Then MissingNums = MissingNums + 1
        End If
    Next item

End Function


Private Function SetUnion(ByVal a As String, ByVal b As String) As String

    Dim item As Variant

    SetUnion = a

    For Each item In Split(b, "|")
        If item <> vbNullString Then
            If InStr(1, SetUnion, "|" & item & "|", vbBinaryCompare) = 0 Then SetUnion = SetUnion & item & "|"
        End If
    Next item

End Function


Private Function SetCount(ByVal s As String) As Long

    If Len(s) <= 1 Then Exit Function

    SetCount = UBound(Split(Mid$(s, 2, Len(s) - 2), "|")) + 1

End Function


Private Function NewDict() As Object

    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = vbBinaryCompare

End Function


' 시트의 A열 ~ colCount열 (A열 기준 마지막 행까지). 시트가 없으면 Empty
Private Function ReadSheetBlock(ByVal sheetName As String, ByVal colCount As Long) As Variant

    Dim ws As Worksheet
    Dim lastRow As Long

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(sheetName)
    On Error GoTo 0

    If ws Is Nothing Then Exit Function

    lastRow = ws.Cells(ws.rows.Count, 2).End(xlUp).Row
    If ws.Cells(ws.rows.Count, 1).End(xlUp).Row > lastRow Then
        lastRow = ws.Cells(ws.rows.Count, 1).End(xlUp).Row
    End If

    If lastRow < 2 Then Exit Function

    ReadSheetBlock = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, colCount)).Value2

End Function
