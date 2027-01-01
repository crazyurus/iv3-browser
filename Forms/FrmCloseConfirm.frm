VERSION 5.00
Begin VB.Form FrmCloseConfirm
   Caption         =   "关闭所有选项卡"
   ClientHeight    =   3120
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6200
   BorderStyle     =   3  'Fixed Dialog
   ControlBox      =   -1  'True
   BeginProperty Font
      Name            =   "Microsoft YaHei"
      Size            =   9
      Charset         =   134
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "FrmCloseConfirm"
   MaxButton        =   0   'False
   MinButton        =   0   'False
   ScaleHeight     =   3120
   ScaleWidth      =   6200
   StartUpPosition =   2  '屏幕中心
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "取消"
      Height          =   380
      Left            =   4820
      TabIndex        =   4
      Top             =   2460
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose
      Caption         =   "关闭所有选项卡"
      Default         =   -1  'True
      Height          =   380
      Left            =   3260
      TabIndex        =   3
      Top             =   2460
      Width           =   1450
   End
   Begin VB.CheckBox chkAsk
      Caption         =   "关闭多个选项卡时始终提示"
      Height          =   280
      Left            =   900
      TabIndex        =   2
      Top             =   1760
      Value           =   1  'Checked
      Width           =   4700
   End
   Begin VB.Label lblMessage
      Caption         =   "关闭窗口将同时关闭当前打开的选项卡。"
      Height          =   720
      Left            =   900
      TabIndex        =   1
      Top             =   760
      Width           =   4900
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblHeading
      Caption         =   "是否关闭所有选项卡？"
      BeginProperty Font
         Name            =   "Microsoft YaHei"
         Size            =   11
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   320
      Left            =   900
      TabIndex        =   0
      Top             =   300
      Width           =   4900
   End
   Begin VB.Image imgIcon
      Height          =   480
      Left            =   280
      Top             =   320
      Width           =   480
   End
End
Attribute VB_Name = "FrmCloseConfirm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'==============================================================
' Cr4zy Uru5 Browser - FrmCloseConfirm
' 多选项卡关闭确认对话框。
' Author: Cr4zy Uru5
'==============================================================

Private Const IDI_QUESTION As Long = 32514

Public CancelClose As Boolean
Public AskNextTime As Boolean
Private m_positioned As Boolean

Private Sub Form_Activate()
    If Not m_positioned Then
        m_positioned = True
        CenterWindowOnScreen Me.hWnd
    End If
End Sub

Private Sub Form_Load()
    CancelClose = True
    AskNextTime = True
    chkAsk.Value = vbChecked
    Set imgIcon.Picture = GetSystemIconPicture(IDI_QUESTION)
End Sub

Public Sub SetTabCount(ByVal tabCount As Long)
    lblMessage.Caption = "您当前打开了 " & CStr(tabCount) & _
                         " 个选项卡。关闭窗口将同时关闭这些页面。"
End Sub

Private Sub cmdClose_Click()
    CancelClose = False
    AskNextTime = (chkAsk.Value = vbChecked)
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    CancelClose = True
    AskNextTime = (chkAsk.Value = vbChecked)
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If UnloadMode = vbFormControlMenu Then
        CancelClose = True
        AskNextTime = (chkAsk.Value = vbChecked)
        Me.Hide
        Cancel = True
    End If
End Sub
