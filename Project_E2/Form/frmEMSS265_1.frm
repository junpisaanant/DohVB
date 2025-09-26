VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS265_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Form1"
   ClientHeight    =   1155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4875
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1155
   ScaleWidth      =   4875
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin EMS.SmartTextBox txtStartDate 
      Height          =   315
      Left            =   1320
      TabIndex        =   4
      Top             =   180
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      Enabled         =   0   'False
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      FixLength       =   0
      BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Left            =   4005
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   180
      Width           =   315
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   2490
      TabIndex        =   1
      Top             =   630
      Width           =   1215
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   1230
      TabIndex        =   0
      Top             =   630
      Width           =   1215
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Left            =   2790
      TabIndex        =   3
      Top             =   180
      Width           =   1140
      _ExtentX        =   2011
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ถึง"
      Height          =   195
      Left            =   2550
      TabIndex        =   6
      Top             =   210
      Width           =   180
   End
   Begin VB.Label lblName 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "ทดเลขมิเตอร์ ตั้งแต่วันที่"
      Height          =   435
      Left            =   270
      TabIndex        =   5
      Top             =   150
      Width           =   1020
   End
End
Attribute VB_Name = "frmEMSS265_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS265_1"
Private Const SCREEN_ID As String = "EMSS265_1"
Private Const TITLE_NAME As String = "ยืนยันการทดเลขมิเตอร์"
Private mStartDate As String

Public Property Get END_DATE() As String
   END_DATE = mskDate.Text
End Property
Public Property Let START_DATE(val As String)
   mStartDate = val
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   mskDate.Text = gConstMskDate
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   Dim tmp As String
   Dim tmp2 As String
   
   If Not Validate_Date(mskDate.Text, True, , "ถึง  ", , False) Then GoTo BEFORE_EXIT
   If Not ValidateDateFromTo(txtStartDate.Text, mskDate.Text, "ทดเลขมิเตอร์ ตั้งแต่วันที่", "ถึง", False) Then GoTo BEFORE_EXIT
   tmp = Mid$(mskDate.Text, 4, 2)
   tmp2 = Mid$(txtStartDate.Text, 4, 2)
   If tmp <> tmp2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "เดือน "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   tmp = Right$(mskDate.Text, 4)
   tmp2 = Right$(txtStartDate.Text, 4)
   If tmp <> tmp2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ปี "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   txtStartDate.Text = mStartDate
   mskDate.Text = mStartDate
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
