Attribute VB_Name = "modeCache"
Option Explicit

' =========================================================
' 0. 전역 캐시 및 검색 인덱스
' =========================================================
Public gInboundData As Variant
Public gTransferData As Variant
Public gCacheLoaded As Boolean

Private mModelRows As Object        ' 모델명 → 입고 일정 행 번호 목록
Private mTransferRows As Object     ' PO + 모델명 → 이송 정보 행 번호 목록


' =========================================================
' 1. 캐시 생성 / 확인 / 초기화
' =========================================================
Public Sub BuildSCMCache(Optional ByVal showMessage As Boolean = False)

    Dim inboundLastRow As Long
    Dim transferLastRow As Long

    On Error GoTo ErrorHandler

    ResetCache

    gInboundData = ReadSheetData("입고 일정", "R", inboundLastRow)
    gTransferData = ReadSheetData("이송 정보", "Z", transferLastRow)

    BuildIndexes

    gCacheLoaded = True

    If showMessage Then
        MsgBox "SCM 데이터 캐시 생성 완료" & vbCrLf & vbCrLf & _
               "입고 일정: " & Format$(Application.Max(0, inboundLastRow - 1), "#,##0") & "행" & vbCrLf & _
               "이송 정보: " & Format$(Application.Max(0, transferLastRow - 1), "#,##0") & "행" & vbCrLf & _
               "고유 모델: " & mModelRows.Count & "개", _
               vbInformation, "SCM 챗봇"
    End If

    Exit Sub

ErrorHandler:

    MsgBox "SCM 캐시 생성 중 오류가 발생했습니다." & vbCrLf & _
           "오류 번호: " & Err.Number & vbCrLf & _
           "오류 내용: " & Err.Description, _
           vbExclamation, "SCM 챗봇"

    ResetCache

End Sub

' F열 기준 마지막 행까지 A열 ~ lastColumn 읽기 (필터로 숨겨진 행 포함)
Private Function ReadSheetData( _
    ByVal sheetName As String, _
    ByVal lastColumn As String, _
    ByRef lastRow As Long) As Variant

    With ThisWorkbook.Worksheets(sheetName)

        ' End(xlUp)은 필터로 숨겨진 아래쪽 행을 놓치므로 사용하지 않음
        lastRow = .UsedRange.Row + .UsedRange.Rows.Count - 1

        Do While lastRow >= 2
            If Not IsEmpty(.Cells(lastRow, "F").Value2) Then Exit Do
            lastRow = lastRow - 1
        Loop

        If lastRow >= 2 Then
            ReadSheetData = .Range("A1:" & lastColumn & lastRow).Value2
        End If

    End With

End Function


Public Function EnsureSCMCache() As Boolean

    If Not gCacheLoaded Then BuildSCMCache False

    EnsureSCMCache = gCacheLoaded

End Function


Public Sub RefreshSCMCache()

    BuildSCMCache True

End Sub


Public Sub ClearSCMCache()

    ResetCache

    MsgBox "SCM 캐시를 초기화했습니다.", vbInformation

End Sub


Private Sub ResetCache()

    gCacheLoaded = False
    gInboundData = Empty
    gTransferData = Empty

    Set mModelRows = Nothing
    Set mTransferRows = Nothing

End Sub


' =========================================================
' 2. 검색 인덱스
' =========================================================
Private Sub BuildIndexes()

    Dim i As Long
    Dim modelName As String

    Set mModelRows = NewTextDictionary()
    Set mTransferRows = NewTextDictionary()

    If IsArray(gInboundData) Then

        For i = 2 To UBound(gInboundData, 1)

            modelName = SafeCacheText(gInboundData(i, 6))

            If modelName <> vbNullString Then AddRow mModelRows, modelName, i

        Next i

    End If

    If IsArray(gTransferData) Then

        For i = 2 To UBound(gTransferData, 1)

            AddRow mTransferRows, _
                   TransferKey(ChatText(gTransferData(i, 26)), _
                               ChatText(gTransferData(i, 6))), i

        Next i

    End If

End Sub


Private Function NewTextDictionary() As Object

    Set NewTextDictionary = CreateObject("Scripting.Dictionary")
    NewTextDictionary.CompareMode = vbTextCompare

End Function


Private Sub AddRow(ByVal dict As Object, ByVal key As String, ByVal rowNo As Long)

    If Not dict.Exists(key) Then dict.Add key, New Collection

    dict(key).Add rowNo

End Sub


Private Function TransferKey(ByVal poNo As String, ByVal modelName As String) As String

    TransferKey = poNo & ChrW(30) & modelName

End Function


' =========================================================
' 3. 검색
' =========================================================
Public Function ModelExistsInCache(ByVal modelName As String) As Boolean

    If Not gCacheLoaded Then Exit Function

    ModelExistsInCache = mModelRows.Exists(Trim$(modelName))

End Function


Public Function FindModelsFromCache( _
    ByVal keyword As String, _
    Optional ByVal maxResults As Long = 15) As Collection

    Dim result As New Collection
    Dim modelName As Variant

    Set FindModelsFromCache = result

    keyword = Trim$(keyword)

    If Not gCacheLoaded Or keyword = vbNullString Then Exit Function

    For Each modelName In mModelRows.keys

        If StrComp(Left$(modelName, Len(keyword)), keyword, vbTextCompare) = 0 Then

            result.Add modelName

            If result.Count >= maxResults Then Exit For

        End If

    Next modelName

End Function


Public Function GetModelRowsFromCache(ByVal modelName As String) As Collection

    If ModelExistsInCache(modelName) Then
        Set GetModelRowsFromCache = mModelRows(Trim$(modelName))
    Else
        Set GetModelRowsFromCache = New Collection
    End If

End Function


Public Function GetTransferRowsFromCache( _
    ByVal poNo As String, _
    ByVal modelName As String) As Collection

    Dim key As String

    key = TransferKey(poNo, modelName)

    If mTransferRows.Exists(key) Then
        Set GetTransferRowsFromCache = mTransferRows(key)
    Else
        Set GetTransferRowsFromCache = New Collection
    End If

End Function


' =========================================================
' 4. 공통 값 변환
' =========================================================
Public Function SafeCacheText(ByVal v As Variant) As String

    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function

    SafeCacheText = Trim$(CStr(v))

End Function


' 빈 값은 "미정"으로 표시
Public Function ChatText(ByVal v As Variant) As String

    ChatText = SafeCacheText(v)

    If ChatText = vbNullString Then ChatText = "미정"

End Function


Public Function SafeCacheNumber(ByVal v As Variant) As Double

    Dim s As String

    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function

    If IsNumeric(v) Then
        SafeCacheNumber = CDbl(v)
        Exit Function
    End If

    s = Replace$(Trim$(CStr(v)), ",", vbNullString)

    If IsNumeric(s) Then SafeCacheNumber = CDbl(s)

End Function


