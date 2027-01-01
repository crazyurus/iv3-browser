VERSION 5.00
Object = "{1DFB9290-3E7B-4CDC-988E-D4FBE79CCA20}#9.0#0"; "IV3.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Begin VB.Form FrmMain
   Caption         =   "Cr4zy Uru5 浏览器"
   ClientHeight    =   7200
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   12000
   KeyPreview       =   -1  'True
   LinkTopic       =   "FrmMain"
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
   Begin ComctlLib.Toolbar toolbarMain
      Align           =   1  'Align Top
      Height          =   720
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   1270
   End
   Begin VB.PictureBox panelAddress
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
      Begin VB.ComboBox cboAddress
         Height          =   315
         Left            =   780
         TabIndex        =   3
         Top             =   60
         Width           =   9960
      End
      Begin VB.Label labelAddress
         AutoSize        =   -1  'True
         Caption         =   "地址(&D):"
         Height          =   180
         Left            =   120
         TabIndex        =   2
         Top             =   120
         Width           =   585
      End
   End
   Begin IV3.ucTabWeb webBrowser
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
   Begin VB.Timer timerMain
      Interval        =   300
      Left            =   11520
      Top             =   1200
   End
   Begin ComctlLib.ImageList imageListToolbar
      Left            =   11160
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      ImageWidth      =   32
      ImageHeight     =   32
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
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'==============================================================
' Cr4zy Uru5 Browser - FrmMain
' 主窗体：多标签浏览、地址栏、收藏菜单、工具栏与窗口状态协调。
' Author: Cr4zy Uru5
'==============================================================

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
Private m_autoCompleteBound As Boolean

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

    SetupToolbar
    mnuViewActivateNew.Checked = True
    mnuViewStatus.Checked = True
    mnuViewNewTabButton.Checked = True
    mnuViewWarnClose.Checked = (GetSetting(SETTINGS_APP, "Settings", "WarnCloseTabs", "1") = "1")

    cboAddress.Text = HOME_BLANK_URL

    webBrowser.DisplayImages = True
    webBrowser.DisplayNewTabBt = True
    webBrowser.StatusBar = True
    webBrowser.SimpleOpen = False
    webBrowser.SimpleRefresh = False
    webBrowser.SimpleActive = False
    webBrowser.AutoCloseMsgBox = False
    webBrowser.Silent = True

    LayoutAddressBar
    UpdateBrowserState
    timerMain.Enabled = True
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    If Me.WindowState = vbMinimized Then Exit Sub
    LayoutAddressBar
    webBrowser.Move 0, panelAddress.Top + panelAddress.Height, Me.ScaleWidth, _
        Me.ScaleHeight - panelAddress.Top - panelAddress.Height
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    timerMain.Enabled = False
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbAppWindows Or UnloadMode = vbAppTaskManager Then Exit Sub
    If GetSetting(SETTINGS_APP, "Settings", "WarnCloseTabs", "1") <> "1" Then Exit Sub

    Dim tabCount As Long
    tabCount = TabCountSafe()
    If tabCount <= 1 Then Exit Sub

    Dim dlg As FrmCloseConfirm
    Set dlg = New FrmCloseConfirm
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
    Const RIGHT_GAP As Long = 180
    Const CONTROL_HEIGHT As Long = 315

    Dim comboWidth As Long
    Dim top As Long

    comboWidth = panelAddress.ScaleWidth - COMBO_LEFT - RIGHT_GAP
    If comboWidth < 1800 Then comboWidth = 1800

    top = (panelAddress.ScaleHeight - CONTROL_HEIGHT) \ 2
    labelAddress.Move LABEL_LEFT, top + 60
    cboAddress.Move COMBO_LEFT, top, comboWidth
End Sub

Private Sub toolbarMain_ButtonClick(ByVal Button As ComctlLib.Button)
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
    webBrowser.OpenURL url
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
    ActiveIndex = webBrowser.ActiveTab
    If Err.Number <> 0 Then
        Err.Clear
        ActiveIndex = 0
    End If
End Function

Private Function TabCountSafe() As Long
    On Error Resume Next
    TabCountSafe = webBrowser.TabCount
    If Err.Number <> 0 Or TabCountSafe <= 0 Then
        Err.Clear
        TabCountSafe = webBrowser.CurTabCount
    End If
    If TabCountSafe < 0 Then TabCountSafe = 0
End Function

Private Sub CreateNewTab(Optional ByVal url As String = HOME_BLANK_URL)
    On Error Resume Next
    webBrowser.NewTab url, m_activateNewTab
End Sub

Private Sub CloseCurrentTab()
    On Error Resume Next
    RememberTabUrl ActiveIndex
    webBrowser.CloseTab ActiveIndex
End Sub

Private Sub RememberTabUrl(ByVal tabIndex As Integer)
    Dim url As String

    On Error Resume Next
    url = CStr(webBrowser.LocationURL(tabIndex))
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

Private Sub SetupToolbar()
    On Error Resume Next

    Dim iconFiles(0 To 5) As String
    Dim buttonKeys(0 To 5) As String
    Dim captions(0 To 5) As String
    Dim toolTips(0 To 5) As String
    Dim i As Long
    Dim picture As stdole.IPictureDisp
    Dim imageIndex As Long

    iconFiles(0) = "ie-back.ico"
    iconFiles(1) = "ie-forward.ico"
    iconFiles(2) = "ie-stop.ico"
    iconFiles(3) = "ie-refresh.ico"
    iconFiles(4) = "ie-home.ico"
    iconFiles(5) = "ie-search.ico"

    buttonKeys(0) = "Back"
    buttonKeys(1) = "Forward"
    buttonKeys(2) = "Stop"
    buttonKeys(3) = "Refresh"
    buttonKeys(4) = "Home"
    buttonKeys(5) = "Search"

    captions(0) = "后退"
    captions(1) = "前进"
    captions(2) = "停止"
    captions(3) = "刷新"
    captions(4) = "主页"
    captions(5) = "搜索"

    toolTips(0) = "后退 (Alt+Left)"
    toolTips(1) = "前进 (Alt+Right)"
    toolTips(2) = "停止 (Esc)"
    toolTips(3) = "刷新 (F5)"
    toolTips(4) = "主页 (Alt+Home)"
    toolTips(5) = "搜索"

    imageListToolbar.ListImages.Clear

    For i = 0 To UBound(iconFiles)
        Set picture = LoadPicture(App.Path & "\Icons\" & iconFiles(i))
        If Not picture Is Nothing Then
            imageListToolbar.ListImages.Add , buttonKeys(i) & "Icon", picture
            Set picture = Nothing
        End If
    Next i

    Set toolbarMain.ImageList = imageListToolbar
    toolbarMain.Buttons.Clear
    toolbarMain.Appearance = 0

    For i = 0 To UBound(buttonKeys)
        imageIndex = 0
        imageIndex = imageListToolbar.ListImages(buttonKeys(i) & "Icon").Index

        If imageIndex > 0 Then
            toolbarMain.Buttons.Add , buttonKeys(i), captions(i), 0, imageIndex
        Else
            toolbarMain.Buttons.Add , buttonKeys(i), captions(i), 0
        End If

        toolbarMain.Buttons(buttonKeys(i)).ToolTipText = toolTips(i)
    Next i
End Sub

Private Sub GoBackCurrent()
    On Error Resume Next
    webBrowser.GoBack ActiveIndex
End Sub

Private Sub GoForwardCurrent()
    On Error Resume Next
    webBrowser.GoForward ActiveIndex
End Sub

Private Sub RefreshCurrent()
    On Error Resume Next
    webBrowser.DoRefresh ActiveIndex
End Sub

Private Sub StopCurrent()
    On Error Resume Next
    webBrowser.DoStop ActiveIndex
End Sub

Private Sub GoHomeCurrent()
    Dim homeUrl As String
    homeUrl = GetIEStartPage()
    If LenB(homeUrl) > 0 Then NavigateAddress homeUrl Else webBrowser.GoHome ActiveIndex
End Sub

Private Sub SearchCurrent()
    On Error Resume Next
    webBrowser.GoSearch ActiveIndex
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
    url = CStr(webBrowser.LocationURL(idx))

    If Err.Number = 0 Then
        If Not m_addressFocus And cboAddress.Text <> url Then cboAddress.Text = url
        If url <> m_lastUrl Then
            AddHistory url
            m_lastUrl = url
        End If
    Else
        Err.Clear
    End If

    title = CStr(webBrowser.LocationName(idx))
    If Err.Number = 0 And LenB(title) > 0 Then
        Me.Caption = title & " - " & APP_TITLE
    Else
        Err.Clear
        Me.Caption = APP_TITLE
    End If

    canBack = CBool(webBrowser.CanGoBack(idx))
    If Err.Number <> 0 Then Err.Clear
    canForward = CBool(webBrowser.CanForward(idx))
    If Err.Number <> 0 Then Err.Clear
    busy = CBool(webBrowser.Busy(idx))
    If Err.Number <> 0 Then Err.Clear

    toolbarMain.Buttons("Back").Enabled = canBack
    toolbarMain.Buttons("Forward").Enabled = canForward
    toolbarMain.Buttons("Stop").Enabled = busy
    mnuViewBack.Enabled = canBack
    mnuViewForward.Enabled = canForward
    mnuViewStop.Enabled = busy
    mnuFileReopen.Enabled = (m_closedUrls.Count > 0)
End Sub

Private Sub timerMain_Timer()
    If Not m_autoCompleteBound Then
        EnableUrlAutoComplete cboAddress.hWnd
        m_autoCompleteBound = True
    End If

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
    webBrowser.CloseAllTab ActiveIndex
End Sub

Private Sub mnuFileCloseAll_Click()
    webBrowser.CloseAllTab
End Sub

Private Sub mnuFileSave_Click()
    webBrowser.ShowSave ActiveIndex
End Sub

Private Sub mnuFilePageSetup_Click()
    On Error Resume Next
    ' OLECMDID_PAGESETUP = 8，OLECMDEXECOPT_DONTPROMPTUSER = 1
    webBrowser.ExecWB ActiveIndex, 8, 1
End Sub

Private Sub mnuFilePrint_Click()
    webBrowser.ShowPrint ActiveIndex
End Sub

Private Sub mnuFilePrintPreview_Click()
    webBrowser.ShowPrintView ActiveIndex
End Sub

Private Sub mnuFileProperties_Click()
    webBrowser.ShowAttribute ActiveIndex
End Sub

Private Sub mnuFileExit_Click()
    Unload Me
End Sub

Private Sub mnuEditFind_Click()
    webBrowser.ShowFind
End Sub

Private Sub mnuEditSelectAll_Click()
    webBrowser.DoSelectAll ActiveIndex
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
    webBrowser.StatusBar = m_showStatusBar
End Sub

Private Sub mnuViewNewTabButton_Click()
    Dim visible As Boolean
    visible = Not mnuViewNewTabButton.Checked
    mnuViewNewTabButton.Checked = visible
    webBrowser.DisplayNewTabBt = visible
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
    info = "Cr4zy Uru5 浏览器" & vbCrLf & _
           "版本 1.3.0" & vbCrLf & _
           "作者：Cr4zy Uru5" & vbCrLf & _
           "基于 IV3.ocx / ucTabWeb 多标签浏览控件与 Internet Explorer 内核。" & vbCrLf & _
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
    url = CStr(webBrowser.LocationURL(idx))

    If LenB(url) = 0 Or url = HOME_BLANK_URL Then
        MsgBox "当前没有可添加的网页地址。", vbInformation, "添加收藏"
        Exit Sub
    End If

    title = CStr(webBrowser.LocationName(idx))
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

Private Sub webBrowser_TabMouseUp(TabIndex As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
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
            webBrowser.CloseTab m_mouseIndex
        Case 1: webBrowser.CloseAllTab m_mouseIndex
        Case 2: webBrowser.CloseAllTab
        Case 3: webBrowser.NewTab webBrowser.LocationURL(m_mouseIndex), m_activateNewTab
        Case 4: webBrowser.DoRefresh m_mouseIndex
    End Select
End Sub

Private Sub MenuTabNew_Click()
    CreateNewTab HOME_BLANK_URL
End Sub
