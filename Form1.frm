VERSION 5.00
Object = "{1DFB9290-3E7B-4CDC-988E-D4FBE79CCA20}#9.0#0"; "IV3.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Form1
   Caption         =   "Cr4zy Uru5 浏览器"
   ClientHeight    =   7200
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   12000
   KeyPreview       =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   12000
   StartUpPosition =   3  '窗口缺省
   BeginProperty Font
      Name            =   "Microsoft YaHei"
      Size            =   9
      Charset         =   134
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Begin MSComctlLib.Toolbar tbToolBar
      Align           =   1  'Align Top
      Height          =   675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   1191
      ButtonWidth     =   900
      ButtonHeight    =   794
      Appearance      =   0
      ImageList       =   "imlIcons"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628}
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "后退"
            Key             =   "Back"
            Object.ToolTipText     =   "后退 (Alt+Left)"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "前进"
            Key             =   "Forward"
            Object.ToolTipText     =   "前进 (Alt+Right)"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "停止"
            Key             =   "Stop"
            Object.ToolTipText     =   "停止 (Esc)"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "刷新"
            Key             =   "Refresh"
            Object.ToolTipText     =   "刷新 (F5)"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "主页"
            Key             =   "Home"
            Object.ToolTipText     =   "主页 (Alt+Home)"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628}
            Caption         =   "搜索"
            Key             =   "Search"
            Object.ToolTipText     =   "搜索"
            ImageIndex      =   6
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picAddress
      Align           =   1  'Align Top
      BackColor       =   -2147483633
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   0
      ScaleHeight     =   450
      ScaleWidth      =   12000
      TabIndex        =   1
      Top             =   675
      Width           =   12000
      Begin VB.CommandButton cmdGo
         Caption         =   "转到(&G)"
         Height          =   300
         Left            =   10920
         TabIndex        =   5
         Top             =   75
         Width           =   840
      End
      Begin VB.ComboBox cboAddress
         Height          =   315
         Left            =   780
         TabIndex        =   3
         Top             =   60
         Width           =   9960
      End
      Begin VB.Label lblAddress
         AutoSize        =   -1  'True
         Caption         =   "地址(&D):"
         Height          =   180
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   585
      End
   End
   Begin IV3.ucTabWeb ucTabWeb1
      Height          =   6045
      Left            =   0
      TabIndex        =   4
      Top             =   1155
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   10451
      BackColor       =   -2147483633
      Silent          =   0   'False
      AutoCloseMsgBox =   0   'False
      DisplayImages   =   -1  'True
      DisplayNewTabBt =   -1  'True
      StatusBar       =   -1  'True
      SimpleOpen      =   0   'False
      SimpleRefresh   =   0   'False
      SimpleActive    =   0   'False
      DrawLeft        =   3
      DrawRight       =   50
   End
   Begin VB.Timer tmrUpdate
      Interval        =   300
      Left            =   11520
      Top             =   1200
   End
   Begin MSComctlLib.ImageList imlIcons
      Left            =   11160
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   24
      ImageHeight     =   24
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628}
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "Form1.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "Form1.frx":02E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "Form1.frx":05C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "Form1.frx":08A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "Form1.frx":0B88
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628}
            Picture         =   "Form1.frx":0E6A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile
      Caption         =   "文件(&F)"
      Begin VB.Menu mnuFileNew
         Caption         =   "新建选项卡(&N)"
         Shortcut        =   ^T
      End
      Begin VB.Menu mnuFileOpen
         Caption         =   "打开本地文件(&O)..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuFileReopen
         Caption         =   "重新打开已关闭选项卡(&R)"
      End
      Begin VB.Menu mnuFileSep1
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileClose
         Caption         =   "关闭当前选项卡(&C)"
         Shortcut        =   ^W
      End
      Begin VB.Menu mnuFileCloseOthers
         Caption         =   "关闭其他选项卡(&O)"
      End
      Begin VB.Menu mnuFileCloseAll
         Caption         =   "关闭全部选项卡(&A)"
      End
      Begin VB.Menu mnuFileSep2
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileSave
         Caption         =   "另存为(&S)..."
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuFilePageSetup
         Caption         =   "页面设置(&U)..."
      End
      Begin VB.Menu mnuFilePrint
         Caption         =   "打印(&P)..."
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuFilePrintPreview
         Caption         =   "打印预览(&V)"
      End
      Begin VB.Menu mnuFileProperties
         Caption         =   "页面属性(&R)"
      End
      Begin VB.Menu mnuFileSep3
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileExit
         Caption         =   "退出(&X)"
      End
   End
   Begin VB.Menu mnuEdit
      Caption         =   "编辑(&E)"
      Begin VB.Menu mnuEditFind
         Caption         =   "在当前页中查找(&F)..."
         Shortcut        =   ^F
      End
      Begin VB.Menu mnuEditSelectAll
         Caption         =   "全选(&A)"
      End
   End
   Begin VB.Menu mnuView
      Caption         =   "查看(&V)"
      Begin VB.Menu mnuViewBack
         Caption         =   "后退(&B)"
      End
      Begin VB.Menu mnuViewForward
         Caption         =   "前进(&F)"
      End
      Begin VB.Menu mnuViewStop
         Caption         =   "停止(&S)"
      End
      Begin VB.Menu mnuViewRefresh
         Caption         =   "刷新(&R)"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuViewHome
         Caption         =   "主页(&H)"
      End
      Begin VB.Menu mnuViewSearch
         Caption         =   "搜索(&E)"
      End
      Begin VB.Menu mnuViewSource
         Caption         =   "查看源文件(&C)"
      End
      Begin VB.Menu mnuViewSep1
         Caption         =   "-"
      End
      Begin VB.Menu mnuViewStatus
         Caption         =   "显示状态栏(&T)"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewNewTabButton
         Caption         =   "显示新建选项卡按钮(&N)"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewActivateNew
         Caption         =   "新建选项卡后立即切换(&A)"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewWarnClose
         Caption         =   "关闭多个选项卡前提示(&W)"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu mnuFavorites
      Caption         =   "收藏(&A)"
   End
   Begin VB.Menu mnuTools
      Caption         =   "工具(&T)"
      Begin VB.Menu mnuToolsOptions
         Caption         =   "Internet 选项(&O)..."
      End
   End
   Begin VB.Menu mnuHelp
      Caption         =   "帮助(&H)"
      Begin VB.Menu mnuHelpAbout
         Caption         =   "关于 Cr4zy Uru5 浏览器(&A)"
      End
   End
   Begin VB.Menu MenuTab
      Caption         =   "MenuTab"
      Visible         =   0   'False
      Begin VB.Menu MenuTabItem
         Caption         =   "关闭选项卡(&C)"
         Index           =   0
      End
      Begin VB.Menu MenuTabItem
         Caption         =   "关闭其他选项卡"
         Index           =   1
      End
      Begin VB.Menu MenuTabItem
         Caption         =   "关闭所有选项卡"
         Index           =   2
      End
      Begin VB.Menu MenuTabItem
         Caption         =   "重复打开选项卡"
         Index           =   3
      End
      Begin VB.Menu MenuTabItem
         Caption         =   "刷新页面"
         Index           =   4
      End
      Begin VB.Menu MenuTabSplit1
         Caption         =   "-"
      End
      Begin VB.Menu MenuTabNew
         Caption         =   "新建选项卡(&N)"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const APP_TITLE As String = "Cr4zy Uru5 浏览器"
Private Const SETTINGS_APP As String = "Cr4zyUru5Browser"
Private Const HOME_BLANK_URL As String = "about:blank"
Private Const SEARCH_PREFIX As String = "https://www.baidu.com/s?wd="
Private Const MAX_HISTORY As Long = 30

Private Type tagInitCommonControlsEx
    lngSize             As Long
    lngICC              As Long
End Type

Private Const ICC_USEREX_CLASSES As Long = &H200

Private Declare Function InitCommonControlsEx Lib "comctl32.dll" (iccex As tagInitCommonControlsEx) As Boolean

Private m_mouseIndex As Integer
Private m_activateNewTab As Boolean
Private m_showStatusBar As Boolean
Private m_addressFocus As Boolean
Private m_lastUrl As String
Private m_started As Boolean
Private m_closedUrls As Collection

Private Sub Form_Initialize()
    On Error Resume Next
    Dim iccex As tagInitCommonControlsEx
    iccex.lngSize = LenB(iccex)
    iccex.lngICC = ICC_USEREX_CLASSES
    InitCommonControlsEx iccex
End Sub

Private Sub Form_Load()
    m_activateNewTab = True
    m_showStatusBar = True
    m_started = False
    m_lastUrl = HOME_BLANK_URL
    Set m_closedUrls = New Collection

    Me.Caption = APP_TITLE

    ' 高 DPI 或较小逻辑分辨率下避免初始窗口超出屏幕。
    If Me.Width > Screen.Width * 0.92 Then Me.Width = Screen.Width * 0.92
    If Me.Height > Screen.Height * 0.92 Then Me.Height = Screen.Height * 0.92

    LoadToolbarIcons
    EnableUrlAutoComplete cboAddress.hWnd
    mnuViewActivateNew.Checked = True
    mnuViewStatus.Checked = True
    mnuViewNewTabButton.Checked = True
    mnuViewWarnClose.Checked = (GetSetting(SETTINGS_APP, "Settings", "WarnCloseTabs", "1") = "1")

    cboAddress.Text = HOME_BLANK_URL

    ucTabWeb1.DisplayImages = True
    ucTabWeb1.DisplayNewTabBt = True
    ucTabWeb1.StatusBar = True
    ucTabWeb1.SimpleOpen = False
    ucTabWeb1.SimpleRefresh = False
    ucTabWeb1.SimpleActive = False
    ucTabWeb1.AutoCloseMsgBox = False
    ucTabWeb1.Silent = True

    LayoutAddressBar
    UpdateBrowserState
    tmrUpdate.Enabled = True
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    If Me.WindowState = vbMinimized Then Exit Sub
    LayoutAddressBar
    ucTabWeb1.Move 0, picAddress.Top + picAddress.Height, Me.ScaleWidth, _
        Me.ScaleHeight - picAddress.Top - picAddress.Height
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    tmrUpdate.Enabled = False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbAppWindows Or UnloadMode = vbAppTaskManager Then Exit Sub
    If GetSetting(SETTINGS_APP, "Settings", "WarnCloseTabs", "1") <> "1" Then Exit Sub

    Dim tabCount As Long
    tabCount = TabCountSafe()
    If tabCount <= 1 Then Exit Sub

    Dim dlg As frmCloseConfirm
    Set dlg = New frmCloseConfirm
    dlg.SetTabCount tabCount
    dlg.Show vbModal, Me

    If dlg.CancelClose Then Cancel = 1
    mnuViewWarnClose.Checked = dlg.AskNextTime
    SaveSetting SETTINGS_APP, "Settings", "WarnCloseTabs", IIf(dlg.AskNextTime, "1", "0")
    Unload dlg
    Set dlg = Nothing
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error Resume Next

    If KeyCode = vbKeyEscape Then
        StopCurrent
        KeyCode = 0
        Exit Sub
    End If

    If (Shift And 4) <> 0 Then
        Select Case KeyCode
            Case vbKeyLeft: GoBackCurrent: KeyCode = 0
            Case vbKeyRight: GoForwardCurrent: KeyCode = 0
            Case vbKeyHome: GoHomeCurrent: KeyCode = 0
        End Select
    End If

    If (Shift And 2) <> 0 And KeyCode = vbKeyL Then
        cboAddress.SetFocus
        KeyCode = 0
    End If

    If (Shift And 2) <> 0 And (Shift And 1) <> 0 And KeyCode = vbKeyT Then
        ReopenClosedTab
        KeyCode = 0
    End If
End Sub

Private Sub LayoutAddressBar()
    On Error Resume Next

    Const LABEL_LEFT As Long = 120
    Const COMBO_LEFT As Long = 780
    Const SIDE_GAP As Long = 120
    Const BUTTON_WIDTH As Long = 840
    Const CONTROL_HEIGHT As Long = 315

    Dim comboWidth As Long
    Dim top As Long

    comboWidth = picAddress.ScaleWidth - COMBO_LEFT - BUTTON_WIDTH - SIDE_GAP * 2
    If comboWidth < 1800 Then comboWidth = 1800

    top = (picAddress.ScaleHeight - CONTROL_HEIGHT) \ 2
    lblAddress.Move LABEL_LEFT, top + 60
    cboAddress.Move COMBO_LEFT, top, comboWidth
    cmdGo.Move COMBO_LEFT + comboWidth + SIDE_GAP, top - 15, BUTTON_WIDTH, 300
End Sub

Private Sub tbToolBar_ButtonClick(ByVal Button As MSComctlLib.Button)
    On Error Resume Next
    Select Case Button.Key
        Case "Back": GoBackCurrent
        Case "Forward": GoForwardCurrent
        Case "Stop": StopCurrent
        Case "Refresh": RefreshCurrent
        Case "Home": GoHomeCurrent
        Case "Search": SearchCurrent
    End Select
    UpdateBrowserState
End Sub

Private Sub cmdGo_Click()
    NavigateAddress cboAddress.Text
End Sub

Private Sub cboAddress_GotFocus()
    m_addressFocus = True
    cboAddress.SelStart = 0
    cboAddress.SelLength = Len(cboAddress.Text)
End Sub

Private Sub cboAddress_LostFocus()
    m_addressFocus = False
End Sub

Private Sub cboAddress_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        NavigateAddress cboAddress.Text
    End If
End Sub

Private Sub cboAddress_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then
        KeyCode = 0
        cboAddress.Text = m_lastUrl
    End If
End Sub

Private Sub NavigateAddress(ByVal rawUrl As String)
    Dim url As String
    url = NormalizeUrl(rawUrl)
    If LenB(url) = 0 Then Exit Sub

    cboAddress.Text = url
    m_lastUrl = url

    On Error Resume Next
    ucTabWeb1.OpenURL url
    If Err.Number <> 0 Then
        MsgBox "无法打开网址：" & url & vbCrLf & Err.Description, vbExclamation, "导航失败"
        Err.Clear
    Else
        AddHistory url
    End If
End Sub

Private Function NormalizeUrl(ByVal rawText As String) As String
    Dim s As String
    Dim lower As String

    s = Trim$(rawText)
    If LenB(s) = 0 Then Exit Function

    lower = LCase$(s)
    If Left$(lower, 7) = "http://" Or Left$(lower, 8) = "https://" Or _
       Left$(lower, 6) = "about:" Or Left$(lower, 5) = "file:" Or _
       Left$(lower, 4) = "ftp:" Or Left$(lower, 7) = "mailto:" Or _
       Left$(lower, 11) = "javascript:" Then
        NormalizeUrl = s
    ElseIf LooksLikeDomain(s) Then
        NormalizeUrl = "https://" & s
    Else
        NormalizeUrl = SEARCH_PREFIX & UrlEncodeUtf8(s)
    End If
End Function

Private Function LooksLikeDomain(ByVal s As String) As Boolean
    Dim host As String
    Dim p As Long

    If InStr(s, " ") > 0 Then Exit Function
    host = s

    p = InStr(host, "/")
    If p > 0 Then host = Left$(host, p - 1)
    p = InStr(host, ":")
    If p > 0 Then host = Left$(host, p - 1)

    If LCase$(host) = "localhost" Then
        LooksLikeDomain = True
    ElseIf InStr(host, ".") > 0 Then
        LooksLikeDomain = True
    End If
End Function

Private Function UrlEncodeUtf8(ByVal text As String) As String
    Dim stream As Object
    Dim bytes() As Byte
    Dim i As Long
    Dim b As Long
    Dim out As String

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.Position = 0
    stream.Type = 1
    stream.Position = 3
    bytes = stream.Read
    stream.Close

    For i = LBound(bytes) To UBound(bytes)
        b = bytes(i)
        If (b >= 48 And b <= 57) Or (b >= 65 And b <= 90) Or (b >= 97 And b <= 122) Or _
           b = 45 Or b = 46 Or b = 95 Or b = 126 Then
            out = out & Chr$(b)
        Else
            out = out & "%" & Right$("0" & Hex$(b), 2)
        End If
    Next i

    UrlEncodeUtf8 = out
End Function

Private Sub AddHistory(ByVal url As String)
    Dim i As Long
    If LenB(url) = 0 Or url = HOME_BLANK_URL Then Exit Sub

    For i = 0 To cboAddress.ListCount - 1
        If StrComp(cboAddress.List(i), url, vbTextCompare) = 0 Then
            cboAddress.RemoveItem i
            Exit For
        End If
    Next i

    cboAddress.AddItem url, 0
    Do While cboAddress.ListCount > MAX_HISTORY
        cboAddress.RemoveItem cboAddress.ListCount - 1
    Loop
End Sub

Private Function ActiveIndex() As Integer
    On Error Resume Next
    ActiveIndex = ucTabWeb1.ActiveTab
    If Err.Number <> 0 Then
        Err.Clear
        ActiveIndex = 0
    End If
End Function

Private Function TabCountSafe() As Long
    On Error Resume Next
    TabCountSafe = ucTabWeb1.TabCount
    If Err.Number <> 0 Or TabCountSafe <= 0 Then
        Err.Clear
        TabCountSafe = ucTabWeb1.CurTabCount
    End If
    If TabCountSafe < 0 Then TabCountSafe = 0
End Function

Private Sub CreateNewTab(Optional ByVal url As String = HOME_BLANK_URL)
    On Error Resume Next
    ucTabWeb1.NewTab url, m_activateNewTab
End Sub

Private Sub CloseCurrentTab()
    On Error Resume Next
    RememberTabUrl ActiveIndex
    ucTabWeb1.CloseTab ActiveIndex
End Sub

Private Sub RememberTabUrl(ByVal tabIndex As Integer)
    Dim url As String

    On Error Resume Next
    url = CStr(ucTabWeb1.LocationURL(tabIndex))
    If Err.Number <> 0 Or LenB(url) = 0 Or url = HOME_BLANK_URL Then Exit Sub

    m_closedUrls.Add url
    Do While m_closedUrls.Count > 20
        m_closedUrls.Remove 1
    Loop
End Sub

Private Sub ReopenClosedTab()
    If m_closedUrls Is Nothing Or m_closedUrls.Count = 0 Then Exit Sub

    Dim url As String
    url = CStr(m_closedUrls(m_closedUrls.Count))
    m_closedUrls.Remove m_closedUrls.Count
    CreateNewTab url
End Sub

Private Sub LoadToolbarIcons()
    On Error Resume Next

    Dim names(0 To 5) As String
    Dim baseCount As Long
    Dim i As Long
    Dim picture As stdole.IPictureDisp

    names(0) = "ie-back.ico"
    names(1) = "ie-forward.ico"
    names(2) = "ie-stop.ico"
    names(3) = "ie-refresh.ico"
    names(4) = "ie-home.ico"
    names(5) = "ie-search.ico"

    baseCount = imlIcons.ListImages.Count

    For i = 0 To UBound(names)
        Set picture = LoadPicture(App.Path & "\Icons\" & names(i))
        If picture Is Nothing Then Exit Sub
        imlIcons.ListImages.Add , , picture
        Set picture = Nothing
    Next i

    For i = 1 To 6
        tbToolBar.Buttons(i).Image = baseCount + i
    Next i
End Sub

Private Sub GoBackCurrent()
    On Error Resume Next
    ucTabWeb1.GoBack ActiveIndex
End Sub

Private Sub GoForwardCurrent()
    On Error Resume Next
    ucTabWeb1.GoForward ActiveIndex
End Sub

Private Sub RefreshCurrent()
    On Error Resume Next
    ucTabWeb1.DoRefresh ActiveIndex
End Sub

Private Sub StopCurrent()
    On Error Resume Next
    ucTabWeb1.DoStop ActiveIndex
End Sub

Private Sub GoHomeCurrent()
    Dim homeUrl As String
    homeUrl = GetIEStartPage()
    If LenB(homeUrl) > 0 Then NavigateAddress homeUrl Else ucTabWeb1.GoHome ActiveIndex
End Sub

Private Sub SearchCurrent()
    On Error Resume Next
    ucTabWeb1.GoSearch ActiveIndex
End Sub

Private Sub UpdateBrowserState()
    On Error Resume Next

    Dim idx As Integer
    Dim url As String
    Dim title As String
    Dim canBack As Boolean
    Dim canForward As Boolean
    Dim busy As Boolean

    idx = ActiveIndex()
    url = CStr(ucTabWeb1.LocationURL(idx))

    If Err.Number = 0 Then
        If Not m_addressFocus And cboAddress.Text <> url Then cboAddress.Text = url
        If url <> m_lastUrl Then
            AddHistory url
            m_lastUrl = url
        End If
    Else
        Err.Clear
    End If

    title = CStr(ucTabWeb1.LocationName(idx))
    If Err.Number = 0 And LenB(title) > 0 Then
        Me.Caption = title & " - " & APP_TITLE
    Else
        Err.Clear
        Me.Caption = APP_TITLE
    End If

    canBack = CBool(ucTabWeb1.CanGoBack(idx))
    If Err.Number <> 0 Then Err.Clear
    canForward = CBool(ucTabWeb1.CanForward(idx))
    If Err.Number <> 0 Then Err.Clear
    busy = CBool(ucTabWeb1.Busy(idx))
    If Err.Number <> 0 Then Err.Clear

    tbToolBar.Buttons("Back").Enabled = canBack
    tbToolBar.Buttons("Forward").Enabled = canForward
    tbToolBar.Buttons("Stop").Enabled = busy
    mnuViewBack.Enabled = canBack
    mnuViewForward.Enabled = canForward
    mnuViewStop.Enabled = busy
    mnuFileReopen.Enabled = (m_closedUrls.Count > 0)
End Sub

Private Sub tmrUpdate_Timer()
    If Not m_started Then
        m_started = True
        NavigateAddress GetIEStartPage()
    End If
    UpdateBrowserState
End Sub

Private Sub mnuFileNew_Click()
    CreateNewTab HOME_BLANK_URL
End Sub

Private Sub mnuFileOpen_Click()
    Dim path As String
    path = ShowOpenHtmlDialog(Me.hWnd)
    If LenB(path) > 0 Then NavigateAddress "file:///" & Replace$(path, "\", "/")
End Sub

Private Sub mnuFileReopen_Click()
    ReopenClosedTab
End Sub

Private Sub mnuFileClose_Click()
    CloseCurrentTab
End Sub

Private Sub mnuFileCloseOthers_Click()
    ucTabWeb1.CloseAllTab ActiveIndex
End Sub

Private Sub mnuFileCloseAll_Click()
    ucTabWeb1.CloseAllTab
End Sub

Private Sub mnuFileSave_Click()
    ucTabWeb1.ShowSave ActiveIndex
End Sub

Private Sub mnuFilePageSetup_Click()
    On Error Resume Next
    ' OLECMDID_PAGESETUP = 8，OLECMDEXECOPT_DONTPROMPTUSER = 1
    ucTabWeb1.ExecWB ActiveIndex, 8, 1
End Sub

Private Sub mnuFilePrint_Click()
    ucTabWeb1.ShowPrint ActiveIndex
End Sub

Private Sub mnuFilePrintPreview_Click()
    ucTabWeb1.ShowPrintView ActiveIndex
End Sub

Private Sub mnuFileProperties_Click()
    ucTabWeb1.ShowAttribute ActiveIndex
End Sub

Private Sub mnuFileExit_Click()
    Unload Me
End Sub

Private Sub mnuEditFind_Click()
    ucTabWeb1.ShowFind
End Sub

Private Sub mnuEditSelectAll_Click()
    ucTabWeb1.DoSelectAll ActiveIndex
End Sub

Private Sub mnuViewBack_Click()
    GoBackCurrent
End Sub

Private Sub mnuViewForward_Click()
    GoForwardCurrent
End Sub

Private Sub mnuViewStop_Click()
    StopCurrent
End Sub

Private Sub mnuViewRefresh_Click()
    RefreshCurrent
End Sub

Private Sub mnuViewHome_Click()
    GoHomeCurrent
End Sub

Private Sub mnuViewSearch_Click()
    SearchCurrent
End Sub

Private Sub mnuViewSource_Click()
    If LenB(m_lastUrl) > 0 And m_lastUrl <> HOME_BLANK_URL Then
        NavigateAddress "view-source:" & m_lastUrl
    End If
End Sub

Private Sub mnuViewStatus_Click()
    m_showStatusBar = Not m_showStatusBar
    mnuViewStatus.Checked = m_showStatusBar
    ucTabWeb1.StatusBar = m_showStatusBar
End Sub

Private Sub mnuViewNewTabButton_Click()
    Dim visible As Boolean
    visible = Not mnuViewNewTabButton.Checked
    mnuViewNewTabButton.Checked = visible
    ucTabWeb1.DisplayNewTabBt = visible
End Sub

Private Sub mnuViewActivateNew_Click()
    m_activateNewTab = Not m_activateNewTab
    mnuViewActivateNew.Checked = m_activateNewTab
End Sub

Private Sub mnuViewWarnClose_Click()
    Dim warn As Boolean
    warn = Not mnuViewWarnClose.Checked
    mnuViewWarnClose.Checked = warn
    SaveSetting SETTINGS_APP, "Settings", "WarnCloseTabs", IIf(warn, "1", "0")
End Sub

Private Sub mnuFavorites_Click()
    Dim action As Long
    Dim url As String

    action = ShowFavoritesMenuForBar(Me.hWnd, 3, url)

    Select Case action
        Case FAV_ACTION_URL
            NavigateAddress ResolveFavoriteTarget(url)
        Case FAV_ACTION_ADD
            AddCurrentToFavorites
        Case FAV_ACTION_ORGANIZE
            OrganizeFavorites Me.hWnd
    End Select
End Sub

Private Sub mnuToolsOptions_Click()
    On Error Resume Next
    Shell "rundll32.exe shell32.dll,Control_RunDLL inetcpl.cpl", vbNormalFocus
End Sub

Private Sub mnuHelpAbout_Click()
    Dim info As String
    info = "版本 1.2.0" & vbCrLf & _
           "基于 IV3.ocx / ucTabWeb 多标签浏览控件与 Internet Explorer 内核" & vbCrLf & _
           "支持多标签、收藏夹级联菜单、地址自动补全、误关标签恢复、系统打印/另存/查找与关闭确认。" & vbCrLf & _
           "Cr4zy Uru5 · 2027"
    ShowWindowsAbout Me.hWnd, APP_TITLE, info
End Sub

Private Sub AddCurrentToFavorites()
    Dim idx As Integer
    Dim url As String
    Dim title As String

    On Error Resume Next
    idx = ActiveIndex()
    url = CStr(ucTabWeb1.LocationURL(idx))

    If LenB(url) = 0 Or url = HOME_BLANK_URL Then
        MsgBox "当前没有可添加的网页地址。", vbInformation, "添加收藏"
        Exit Sub
    End If

    title = CStr(ucTabWeb1.LocationName(idx))
    If LenB(title) = 0 Then title = url

    If Not AddFavoriteWithSystem(url, title) Then SaveFavoriteShortcut url, title
End Sub

Private Function ResolveFavoriteTarget(ByVal url As String) As String
    Dim s As String
    s = Trim$(url)

    If InStr(s, "://") > 0 Or LCase$(Left$(s, 5)) = "file:" Then
        ResolveFavoriteTarget = s
    ElseIf Len(Dir$(s)) > 0 Then
        ResolveFavoriteTarget = "file:///" & Replace$(s, "\", "/")
    Else
        ResolveFavoriteTarget = s
    End If
End Function

Private Sub ucTabWeb1_TabMouseUp(TabIndex As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 2 Then
        m_mouseIndex = TabIndex
        PopupMenu MenuTab
    End If
End Sub

Private Sub MenuTabItem_Click(Index As Integer)
    On Error Resume Next
    Select Case Index
        Case 0
            RememberTabUrl m_mouseIndex
            ucTabWeb1.CloseTab m_mouseIndex
        Case 1: ucTabWeb1.CloseAllTab m_mouseIndex
        Case 2: ucTabWeb1.CloseAllTab
        Case 3: ucTabWeb1.NewTab ucTabWeb1.LocationURL(m_mouseIndex), m_activateNewTab
        Case 4: ucTabWeb1.DoRefresh m_mouseIndex
    End Select
End Sub

Private Sub MenuTabNew_Click()
    CreateNewTab HOME_BLANK_URL
End Sub
