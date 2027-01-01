Attribute VB_Name = "modDialogs"
Option Explicit

'==============================================================
' Cr4zy Uru5 Browser - modDialogs
' 系统通用对话框、地址自动完成与系统图标封装。
' Author: Cr4zy Uru5
'==============================================================

Private Type OPENFILENAMEW
    lStructSize         As Long
    hwndOwner           As Long
    hInstance           As Long
    lpstrFilter         As Long
    lpstrCustomFilter   As Long
    nMaxCustFilter      As Long
    nFilterIndex        As Long
    lpstrFile           As Long
    nMaxFile            As Long
    lpstrFileTitle      As Long
    nMaxFileTitle       As Long
    lpstrInitialDir     As Long
    lpstrTitle          As Long
    flags               As Long
    nFileOffset         As Integer
    nFileExtension      As Integer
    lpstrDefExt         As Long
    lCustData           As Long
    lpfnHook            As Long
    lpTemplateName      As Long
    pvReserved          As Long
    dwReserved          As Long
    flagsEx             As Long
End Type

Private Type GUID
    Data1               As Long
    Data2               As Integer
    Data3               As Integer
    Data4(0 To 7)       As Byte
End Type

Private Type PICTDESC
    cbSize              As Long
    picType             As Long
    hIcon               As Long
    hPal                As Long
End Type

Private Type RECT
    Left                As Long
    Top                 As Long
    Right               As Long
    Bottom              As Long
End Type

Private Type COMBOBOXINFO
    cbSize              As Long
    rcItem              As RECT
    rcButton            As RECT
    stateButton         As Long
    hwndCombo           As Long
    hwndEdit            As Long
    hwndList            As Long
End Type

Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_PATHMUSTEXIST As Long = &H800
Private Const OFN_HIDEREADONLY As Long = &H4
Private Const OFN_EXPLORER As Long = &H80000
Private Const OFN_FLAGS As Long = OFN_EXPLORER Or OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY

Private Const SHACF_URLHISTORY As Long = &H2
Private Const SHACF_URLMRU As Long = &H4
Private Const SHACF_USETAB As Long = &H8
Private Const SHACF_AUTOSUGGEST_FORCE_ON As Long = &H10000000
Private Const SHACF_AUTOAPPEND_FORCE_ON As Long = &H40000000
Private Const SPI_GETWORKAREA As Long = 48
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOZORDER As Long = &H4

Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef pOpenFileName As OPENFILENAMEW) As Long
Private Declare Function FindWindowExW Lib "user32.dll" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As Long, ByVal lpszWindow As Long) As Long
Private Declare Function GetComboBoxInfo Lib "user32.dll" (ByVal hWndCombo As Long, ByRef pcbi As COMBOBOXINFO) As Long
Private Declare Function SHAutoComplete Lib "shlwapi.dll" (ByVal hwndEdit As Long, ByVal dwFlags As Long) As Long
Private Declare Function LoadIconW Lib "user32.dll" (ByVal hInstance As Long, ByVal lpIconName As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32.dll" (ByRef pPictDesc As PICTDESC, ByRef riid As GUID, ByVal fOwn As Long, ByRef ppvObj As stdole.IPictureDisp) As Long
Private Declare Function GetWindowRect Lib "user32.dll" (ByVal hWnd As Long, ByRef lpRect As RECT) As Long
Private Declare Function SystemParametersInfoW Lib "user32.dll" (ByVal uiAction As Long, ByVal uiParam As Long, ByRef pvParam As RECT, ByVal fWinIni As Long) As Long
Private Declare Function SetWindowPos Lib "user32.dll" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long

Public Function ShowOpenHtmlDialog(ByVal hWnd As Long) As String
    Dim ofn As OPENFILENAMEW
    Dim fileBuffer As String
    Dim filter As String
    Dim p As Long

    filter = "网页文件 (*.htm;*.html;*.mht;*.mhtml)" & vbNullChar & _
             "*.htm;*.html;*.mht;*.mhtml" & vbNullChar & _
             "所有文件 (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    fileBuffer = String$(1024, Chr$(0))

    With ofn
        .lStructSize = LenB(ofn)
        .hwndOwner = hWnd
        .lpstrFilter = StrPtr(filter)
        .lpstrFile = StrPtr(fileBuffer)
        .nMaxFile = 1024
        .lpstrTitle = StrPtr("打开网页文件")
        .flags = OFN_FLAGS
    End With

    If GetOpenFileNameW(ofn) <> 0 Then
        p = InStr(fileBuffer, Chr$(0))
        If p > 1 Then
            ShowOpenHtmlDialog = Left$(fileBuffer, p - 1)
        Else
            ShowOpenHtmlDialog = fileBuffer
        End If
    End If
End Function

Public Sub CenterWindowOnScreen(ByVal hWnd As Long)
    Dim workArea As RECT
    Dim windowRect As RECT
    Dim widthPx As Long
    Dim heightPx As Long
    Dim x As Long
    Dim y As Long

    If hWnd = 0 Then Exit Sub
    If SystemParametersInfoW(SPI_GETWORKAREA, 0, workArea, 0) = 0 Then Exit Sub
    If GetWindowRect(hWnd, windowRect) = 0 Then Exit Sub

    widthPx = windowRect.Right - windowRect.Left
    heightPx = windowRect.Bottom - windowRect.Top

    x = workArea.Left + ((workArea.Right - workArea.Left) - widthPx) \ 2
    y = workArea.Top + ((workArea.Bottom - workArea.Top) - heightPx) \ 2
    If x < workArea.Left Then x = workArea.Left
    If y < workArea.Top Then y = workArea.Top

    SetWindowPos hWnd, 0, x, y, 0, 0, SWP_NOSIZE Or SWP_NOZORDER
End Sub

Public Sub EnableUrlAutoComplete(ByVal comboHwnd As Long)
    Dim info As COMBOBOXINFO
    Dim hEdit As Long
    Dim flags As Long
    Dim hr As Long

    If comboHwnd = 0 Then Exit Sub

    info.cbSize = LenB(info)
    If GetComboBoxInfo(comboHwnd, info) <> 0 Then
        hEdit = info.hwndEdit
    End If

    If hEdit = 0 Then
        hEdit = FindWindowExW(comboHwnd, 0, StrPtr("Edit"), 0)
    End If

    ' 不能直接对 ComboBox 句柄调用；SHAutoComplete 只接受内部 Edit。
    If hEdit = 0 Then hEdit = comboHwnd

    flags = SHACF_URLHISTORY Or SHACF_URLMRU Or SHACF_USETAB Or _
            SHACF_AUTOSUGGEST_FORCE_ON Or SHACF_AUTOAPPEND_FORCE_ON

    On Error Resume Next
    hr = SHAutoComplete(hEdit, flags)
    If hr <> 0 Then
        ' 某些精简系统禁用强制开关时，退回 IE 默认 URL 自动完成策略。
        Err.Clear
        SHAutoComplete hEdit, SHACF_URLHISTORY Or SHACF_URLMRU Or SHACF_USETAB
    End If
End Sub

Public Function GetSystemIconPicture(ByVal iconResourceId As Long) As stdole.IPictureDisp
    Dim hIcon As Long
    Dim td As PICTDESC
    Dim iid As GUID
    Dim pic As stdole.IPictureDisp

    hIcon = LoadIconW(0, iconResourceId)
    If hIcon = 0 Then Exit Function

    With iid
        .Data1 = &H7BF80981
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = 139
        .Data4(1) = 187
        .Data4(2) = 0
        .Data4(3) = 170
        .Data4(4) = 0
        .Data4(5) = 48
        .Data4(6) = 12
        .Data4(7) = 171
    End With

    td.cbSize = LenB(td)
    td.picType = 3 ' PICTYPE_ICON
    td.hIcon = hIcon

    If OleCreatePictureIndirect(td, iid, 1, pic) = 0 Then
        Set GetSystemIconPicture = pic
    End If
End Function
