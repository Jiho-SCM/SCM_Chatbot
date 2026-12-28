Attribute VB_Name = "Module2"
Option Explicit

' ============================================================
' SCM 챗봇 배포용 파일 생성
'  - 원본 파일: 수식 및 모든 시트 유지
'  - 배포용 파일:
'      1) KEEP_SHEETS 시트의 수식을 값으로 변환
'      2) 그 외 모든 시트 삭제
'      3) 필터, 숨김 행/열, 스크롤, 선택 셀, 틀 고정은 현재 화면 그대로 유지
'  - 저장 위치: 바탕화면
'  - 파일명: 원본 파일명 + V.xlsm
' ============================================================

' 남길 시트
Private Const KEEP_SHEETS As String = "입고 일정,이송 정보,배정요약,자연어사전,자연어동의어"


Public Sub CreateSCMDistributionFile()

    Dim sourceWB As Workbook
    Dim targetWB As Workbook
    Dim wb As Workbook

    Dim sheetNames() As String
    Dim activeName As String
    Dim i As Long

    Dim desktopPath As String
    Dim baseName As String
    Dim finalName As String
    Dim tempPath As String

    Dim oldScreenUpdating As Boolean
    Dim oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean
    Dim oldCalculation As XlCalculation

    Dim currentStep As String
    Dim errNumber As Long
    Dim errText As String

    Set sourceWB = ThisWorkbook
    sheetNames = Split(KEEP_SHEETS, ",")
    activeName = sourceWB.ActiveSheet.Name

    If MsgBox("SCM 챗봇 배포용 파일을 생성합니다." & vbCrLf & vbCrLf & _
              "배포용 파일에는 아래 시트만 남습니다." & vbCrLf & _
              Join(sheetNames, ", ") & vbCrLf & vbCrLf & _
              "계속 진행하시겠습니까?", _
              vbYesNo + vbQuestion, "SCM 배포용 파일 생성") <> vbYes Then Exit Sub

    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldCalculation = Application.Calculation

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ' 1. 파일 형식 확인
    currentStep = "파일 형식 확인"

    If LCase$(Right$(sourceWB.Name, 5)) <> ".xlsm" Then
        Err.Raise vbObjectError + 1001, , "원본 파일을 XLSM 형식으로 저장해 주세요."
    End If

    ' 2. 저장 경로 생성
    currentStep = "저장 경로 생성"

    desktopPath = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    baseName = Left$(sourceWB.Name, Len(sourceWB.Name) - 5)
    finalName = baseName & "V.xlsm"
    tempPath = desktopPath & "\" & baseName & "_TEMP_" & _
               Format(Now, "yyyymmdd_hhnnss") & ".xlsm"

    For Each wb In Application.Workbooks
        If StrComp(wb.Name, finalName, vbTextCompare) = 0 Then
            Err.Raise vbObjectError + 1002, , _
                      finalName & " 파일이 열려 있습니다. 닫고 다시 실행해 주세요."
        End If
    Next wb

    ' 3. 원본 계산 후 복사 (복사본이 다시 계산되지 않도록 수동 계산)
    currentStep = "원본 계산 및 복사"

    Application.CalculateFull
    Application.Calculation = xlCalculationManual
    sourceWB.SaveCopyAs tempPath

    ' 4. 복사본 열기
    currentStep = "복사본 열기"

    Set targetWB = Workbooks.Open(Filename:=tempPath, UpdateLinks:=0, _
                                  ReadOnly:=False, AddToMru:=False)

    ' 5. 수식을 값으로 변환 (시트 삭제 전에 실행)
    For i = 0 To UBound(sheetNames)
        currentStep = sheetNames(i) & " 값 변환"
        ConvertSheetToValues targetWB.Worksheets(sheetNames(i))
    Next i

    ' 6. 불필요한 시트 삭제
    currentStep = "불필요한 시트 삭제"
    DeleteOtherSheets targetWB, sheetNames

    ' 7. 원본에서 보고 있던 시트 선택 (각 시트의 화면 위치는 건드리지 않음)
    currentStep = "화면 위치 설정"

    targetWB.Activate

    If IsKeepSheet(activeName) Then targetWB.Sheets(activeName).Activate

    ' 8. 저장 (기존 V 파일은 덮어쓰기)
    currentStep = "배포용 파일 저장"

    Application.Calculation = oldCalculation
    targetWB.Save
    targetWB.Close SaveChanges:=False
    Set targetWB = Nothing

    FileCopy tempPath, desktopPath & "\" & finalName

CleanUp:

    ' 성공/실패 공통 정리
    On Error Resume Next

    Application.CutCopyMode = False

    If Not targetWB Is Nothing Then targetWB.Close SaveChanges:=False

    If Len(tempPath) > 0 Then
        If Len(Dir(tempPath)) > 0 Then Kill tempPath
    End If

    Application.Calculation = oldCalculation
    Application.EnableEvents = oldEnableEvents
    Application.DisplayAlerts = oldDisplayAlerts
    Application.ScreenUpdating = oldScreenUpdating

    On Error GoTo 0

    If errNumber = 0 Then
        MsgBox "배포용 파일 생성이 완료되었습니다." & vbCrLf & vbCrLf & _
               "파일명: " & finalName & vbCrLf & _
               "저장 위치: " & desktopPath, _
               vbInformation, "생성 완료"
    Else
        MsgBox "배포용 파일 생성 중 오류가 발생했습니다." & vbCrLf & vbCrLf & _
               "작업 단계: " & currentStep & vbCrLf & _
               "오류 번호: " & errNumber & vbCrLf & _
               "오류 내용: " & errText, _
               vbCritical, "오류"
    End If

    Exit Sub

ErrorHandler:

    errNumber = Err.Number
    errText = Err.Description
    Resume CleanUp

End Sub


' ============================================================
' 시트의 모든 수식을 값으로 변환
'  - 필터를 해제하지 않음
'  - 복사/붙여넣기를 쓰지 않아 선택 셀과 스크롤이 유지됨
' ============================================================
Private Sub ConvertSheetToValues(ByVal ws As Worksheet)

    Dim used As Range
    Dim formulas As Variant
    Dim original As Variant
    Dim current As Variant

    Dim r As Long
    Dim c As Long
    Dim startRow As Long

    If Not HasAnyFormula(ws) Then Exit Sub

    If ws.ProtectContents Then
        Err.Raise vbObjectError + 1101, , _
                  "'" & ws.Name & "' 시트의 보호를 해제한 후 다시 실행해 주세요."
    End If

    Set used = ws.UsedRange
    If used.Rows.Count = 1 Then Set used = used.Resize(2)

    ' 변경 전에 전체 값과 수식을 보관 (숨겨진 행 포함)
    original = used.Value2
    formulas = used.Formula

    ' 1) 열마다 연속된 수식 구간을 값으로 교체
    For c = 1 To UBound(formulas, 2)

        r = 1

        Do While r <= UBound(formulas, 1)

            If Left$(CStr(formulas(r, c)), 1) = "=" Then

                startRow = r

                Do While r < UBound(formulas, 1)
                    If Left$(CStr(formulas(r + 1, c)), 1) <> "=" Then Exit Do
                    r = r + 1
                Loop

                WriteBlock used, original, startRow, r, c

            End If

            r = r + 1

        Loop

    Next c

    ' 2) 남은 수식 셀은 한 셀씩 교체
    '    (필터 상태에서는 범위 쓰기가 숨겨진 행에 적용되지 않을 수 있음)
    current = used.Formula

    For c = 1 To UBound(current, 2)
        For r = 1 To UBound(current, 1)
            If Left$(CStr(current(r, c)), 1) = "=" Then
                If used.Cells(r, c).HasFormula Then
                    used.Cells(r, c).Value2 = AsLiteral(original(r, c))
                End If
            End If
        Next r
    Next c

    ' 3) 원래 값과 달라진 셀 복원 (동적 배열로 펼쳐진 셀 등)
    current = used.Value2

    For c = 1 To UBound(original, 2)
        For r = 1 To UBound(original, 1)
            If Not SameValue(original(r, c), current(r, c)) Then
                used.Cells(r, c).Value2 = AsLiteral(original(r, c))
            End If
        Next r
    Next c

    ' 4) 검증: 모든 값이 같고 수식이 없어야 함
    current = used.Value2

    For c = 1 To UBound(original, 2)
        For r = 1 To UBound(original, 1)
            If Not SameValue(original(r, c), current(r, c)) Then
                Err.Raise vbObjectError + 1102, , _
                          "'" & ws.Name & "' 시트의 값이 원본과 다릅니다. 셀: " & _
                          used.Cells(r, c).Address(False, False)
            End If
        Next r
    Next c

    If HasAnyFormula(ws) Then
        Err.Raise vbObjectError + 1103, , _
                  "'" & ws.Name & "' 시트에 수식이 남아 있습니다. 셀: " & _
                  FirstFormulaAddress(used)
    End If

End Sub


' 오류 안내용: 처음 남아 있는 수식 셀 주소
Private Function FirstFormulaAddress(ByVal used As Range) As String

    Dim cell As Range

    For Each cell In used.Cells
        If cell.HasFormula Then
            FirstFormulaAddress = cell.Address(False, False)
            Exit Function
        End If
    Next cell

    FirstFormulaAddress = "확인 불가"

End Function


' 보관한 값을 한 열의 연속 구간에 기록
Private Sub WriteBlock( _
    ByVal used As Range, _
    ByRef original As Variant, _
    ByVal firstRow As Long, _
    ByVal lastRow As Long, _
    ByVal col As Long)

    Dim blockValues() As Variant
    Dim i As Long

    ReDim blockValues(1 To lastRow - firstRow + 1, 1 To 1)

    For i = firstRow To lastRow
        blockValues(i - firstRow + 1, 1) = AsLiteral(original(i, col))
    Next i

    used.Cells(firstRow, col).Resize(lastRow - firstRow + 1, 1).Value2 = blockValues

End Sub


' 문자 결과("001" 등)가 숫자나 날짜로 바뀌지 않도록 처리
Private Function AsLiteral(ByVal v As Variant) As Variant

    If VarType(v) = vbString Then
        AsLiteral = "'" & v
    Else
        AsLiteral = v
    End If

End Function


Private Function SameValue(ByVal a As Variant, ByVal b As Variant) As Boolean

    If VarType(a) <> VarType(b) Then Exit Function

    If IsError(a) Then
        SameValue = (CStr(a) = CStr(b))
    Else
        SameValue = (a = b)
    End If

End Function


Private Function HasAnyFormula(ByVal ws As Worksheet) As Boolean

    Dim formulaState As Variant

    ' True: 전부 수식, False: 수식 없음, Null: 일부만 수식
    formulaState = ws.UsedRange.HasFormula

    If IsNull(formulaState) Then
        HasAnyFormula = True
    Else
        HasAnyFormula = CBool(formulaState)
    End If

End Function


Private Function IsKeepSheet(ByVal sheetName As String) As Boolean

    IsKeepSheet = (InStr(1, "," & KEEP_SHEETS & ",", _
                         "," & sheetName & ",", vbBinaryCompare) > 0)

End Function


' ============================================================
' 남길 시트를 제외한 모든 시트 삭제 (숨김 시트 포함)
' ============================================================
Private Sub DeleteOtherSheets(ByVal targetWB As Workbook, ByRef sheetNames() As String)

    Dim i As Long
    Dim hasVisible As Boolean

    If targetWB.ProtectStructure Then
        Err.Raise vbObjectError + 1201, , _
                  "통합 문서 구조 보호를 해제한 후 다시 실행해 주세요."
    End If

    ' 남길 시트의 표시 상태는 유지하되, 최소 1개는 보여야 삭제 가능
    For i = 0 To UBound(sheetNames)
        If targetWB.Worksheets(sheetNames(i)).Visible = xlSheetVisible Then hasVisible = True
    Next i

    If Not hasVisible Then targetWB.Worksheets(sheetNames(0)).Visible = xlSheetVisible

    For i = targetWB.Sheets.Count To 1 Step -1

        If Not IsKeepSheet(targetWB.Sheets(i).Name) Then

            targetWB.Sheets(i).Visible = xlSheetVisible
            targetWB.Sheets(i).Delete

        End If

    Next i

    If targetWB.Sheets.Count <> UBound(sheetNames) + 1 Then
        Err.Raise vbObjectError + 1202, , "일부 시트가 삭제되지 않았습니다."
    End If

End Sub

