VERSION 5.00
Begin VB.Form frmEMSS292 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form2"
   ClientHeight    =   1665
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6930
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1665
   ScaleWidth      =   6930
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraDetail 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1155
      Left            =   53
      TabIndex        =   1
      Top             =   45
      Width           =   6825
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "1. ทำการแก้ไขรายงานการปฏิบัติงานเครื่องจักร-ยานพาหนะให้ถูกต้อง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   840
         TabIndex        =   5
         Top             =   240
         Width           =   4755
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "2. ในกรณีต้องการแก้ไขส่วนลดหรือค่าปรับ ให้ทำการแก้ไขที่หน้าจอการคำนวณค่าเช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   840
         TabIndex        =   4
         Top             =   510
         Width           =   5835
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "3. ทำการคำนวณค่าเช่าและส่งฝ่ายบัญชีใหม่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   840
         TabIndex        =   3
         Top             =   780
         Width           =   3165
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หลังจากได้รับการอนุมัติให้แก้ไขค่าเช่าแล้ว ให้แก้ไขค่าเช่า ตามขั้นตอน ดังนี้"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   30
         TabIndex        =   2
         Top             =   0
         Width           =   5235
      End
   End
   Begin VB.CommandButton cmd1 
      Caption         =   "ตกลง"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2933
      MaskColor       =   &H00000000&
      TabIndex        =   0
      Top             =   1215
      WhatsThisHelpID =   2
      Width           =   1065
   End
End
Attribute VB_Name = "frmEMSS292"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS292"
Private Const SCREEN_ID = "EMSS292"
Private Const TITLE_NAME = "แจ้งเตือนการแก้ไขค่าเช่า"


Private showDetail As Boolean

Property Get isShowDetail()
   isShowDetail = showDetail
End Property



Private Sub Command1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Unload Me

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Command2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Unload Me

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Command2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
