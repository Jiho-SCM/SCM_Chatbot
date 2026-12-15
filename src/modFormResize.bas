Attribute VB_Name = "modFormResize"
Option Explicit

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

' Windows API 선언 (32/64비트 공통 이름 사용)
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" ( _
    ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr

Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
    ByVal hwnd As LongPtr, lpRect As RECT) As Long

Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, ByVal Y As Long, _
    ByVal cx As Long, ByVal cy As Long, _
    ByVal uFlags As Long) As Long

#If Win64 Then
    Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" ( _
        ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" ( _
        ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#Else
    Private Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" ( _
        ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" ( _
        ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
#End If

' Windows 상수
Private Const GWL_STYLE As Long = -16
Private Const WS_THICKFRAME As Long = &H40000

Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOMOVE As Long = &H2
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_FRAMECHANGED As Long = &H20


' UserForm 창 핸들 찾기
Private Function FindFormWindow(ByVal formCaption As String) As LongPtr

    FindFormWindow = FindWindow("ThunderDFrame", formCaption)

    If FindFormWindow = 0 Then
        FindFormWindow = FindWindow("ThunderXFrame", formCaption)
    End If

End Function


' UserForm 크기 조절 활성화
Public Sub EnableUserFormResize(ByVal formCaption As String)

    Dim hwnd As LongPtr
    Dim style As LongPtr

    hwnd = FindFormWindow(formCaption)
    If hwnd = 0 Then Exit Sub

    style = GetWindowLongPtr(hwnd, GWL_STYLE)

    If (style And WS_THICKFRAME) = 0 Then
        SetWindowLongPtr hwnd, GWL_STYLE, style Or WS_THICKFRAME
    End If

    SetWindowPos hwnd, 0, 0, 0, 0, 0, _
        SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_FRAMECHANGED

End Sub


' UserForm을 Excel 창 오른쪽 하단으로 이동 (크기는 유지)
Public Sub MoveChatBotToBottomRight(ByVal formCaption As String)

    Const MARGIN_RIGHT As Long = 18     ' 화면 픽셀 기준
    Const MARGIN_BOTTOM As Long = 50

    Dim excelHwnd As LongPtr
    Dim formHwnd As LongPtr
    Dim excelRect As RECT
    Dim formRect As RECT

    excelHwnd = Application.hwnd
    formHwnd = FindFormWindow(formCaption)

    If excelHwnd = 0 Or formHwnd = 0 Then Exit Sub

    If GetWindowRect(excelHwnd, excelRect) = 0 Then Exit Sub
    If GetWindowRect(formHwnd, formRect) = 0 Then Exit Sub

    SetWindowPos formHwnd, 0, _
        excelRect.Right - (formRect.Right - formRect.Left) - MARGIN_RIGHT, _
        excelRect.Bottom - (formRect.Bottom - formRect.Top) - MARGIN_BOTTOM, _
        0, 0, SWP_NOSIZE Or SWP_NOZORDER

End Sub


