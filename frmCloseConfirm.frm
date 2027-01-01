VERSION 5.00
Begin VB.Form frmCloseConfirm
   Caption         =   "关闭所有选项卡"
   ClientHeight    =   2520
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   5400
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
   LinkTopic       =   "Form1"
   MaxButton        =   0   'False
   MinButton        =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   5400
   StartUpPosition =   0  '手动
   Begin VB.CommandButton cmdCancel
      Cancel          =   -1  'True
      Caption         =   "取消"
      Height          =   360
      Left            =   4140
      TabIndex        =   4
      Top             =   2040
      Width           =   1080
   End
   Begin VB.CommandButton cmdClose
      Caption         =   "关闭所有选项卡"
      Default         =   -1  'True
      Height          =   360
      Left            =   2760
      TabIndex        =   3
      Top             =   2040
      Width           =   1320
   End
   Begin VB.CheckBox chkAsk
      Caption         =   "关闭多个选项卡时始终提示"
      Height          =   255
      Left            =   840
      TabIndex        =   2
      Top             =   1440
      Value           =   1  'Checked
      Width           =   3720
   End
   Begin VB.Label lblMessage
      Caption         =   "当前窗口包含多个选项卡。"
      Height          =   600
      Left            =   840
      TabIndex        =   1
      Top             =   660
      Width           =   4200
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblHeading
      Caption         =   "是否关闭所有选项卡？"
      BeginProperty Font
         Name            =   "Microsoft YaHei"
         Size            =   10.5
         Charset         =   134
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   840
      TabIndex        =   0
      Top             =   240
      Width           =   4200
   End
   Begin VB.Image imgIcon
      Height          =   480
      Left            =   240
      Top             =   260
      Width           =   480
   End
End
Attribute VB_Name = "frmCloseConfirm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const IDI_QUESTION As Long = 32514

Public CancelClose As Boolean
Public AskNextTime As Boolean

Private Sub Form_Load()
    CancelClose = True
    AskNextTime = True
    chkAsk.Value = vbChecked
    Set imgIcon.Picture = GetSystemIconPicture(IDI_QUESTION)

    ' 显式居中，避免高 DPI 或模态所有者窗口导致启动位置偏到屏幕外。
    Me.Move (Screen.Width - Me.Width) / 2, (Screen.Height - Me.Height) / 2
End Sub

Public Sub SetTabCount(ByVal tabCount As Long)
    lblMessage.Caption = "您正打开 " & CStr(tabCount) & " 个选项卡。" & vbCrLf & vbCrLf & _
                         "关闭窗口时将一并关闭这些页面。"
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
