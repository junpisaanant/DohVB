VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS284 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form2"
   ClientHeight    =   1755
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6525
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1755
   ScaleWidth      =   6525
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdBrown 
      Caption         =   "..."
      Height          =   375
      Left            =   4740
      TabIndex        =   8
      Top             =   670
      Width           =   375
   End
   Begin EMS.SmartTextBox txtBrown 
      Height          =   315
      Left            =   1200
      TabIndex        =   7
      Top             =   705
      Width           =   3495
      _extentx        =   6165
      _extenty        =   556
      borderstyle     =   0
      bordercolor     =   0
      disableforecolor=   0
      maxvalue        =   0
      maxlength       =   0
      scrollbars      =   0
      tabonenter      =   0   'False
      text            =   ""
      fixlength       =   0
      textfont        =   "frmEMSS284.frx":0000
   End
   Begin VB.CheckBox chkCurrent 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ปัจจุบัน"
      Height          =   285
      Left            =   5520
      TabIndex        =   6
      Top             =   270
      Width           =   855
   End
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Index           =   0
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   240
      Width           =   315
   End
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Index           =   1
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   240
      Width           =   315
   End
   Begin VB.CommandButton cmdSave 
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
      Left            =   1920
      MaskColor       =   &H00000000&
      TabIndex        =   1
      Top             =   1200
      WhatsThisHelpID =   2
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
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
      Left            =   3360
      MaskColor       =   &H00000000&
      TabIndex        =   0
      Top             =   1200
      WhatsThisHelpID =   2
      Width           =   1335
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Index           =   0
      Left            =   1200
      TabIndex        =   4
      Top             =   240
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Index           =   1
      Left            =   3480
      TabIndex        =   5
      Top             =   240
      Width           =   1260
      _ExtentX        =   2223
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   1200
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label lblDateTo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ถึง"
      Height          =   255
      Left            =   3120
      TabIndex        =   10
      Top             =   270
      Width           =   255
   End
   Begin VB.Label lblDateFrom 
      BackColor       =   &H00FFFFFF&
      Caption         =   "วันที่เริ่มใช้"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   270
      Width           =   855
   End
End
Attribute VB_Name = "frmEMSS284"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS284"
Private Const SCREEN_ID = "EMSS284"
Private Const TITLE_NAME = "นำลงไฟล์"
Private Const FilterPic = "Text (*.txt)|*.txt"

Private m_Cancel As Boolean
Private mDateFrom As String
Private mDateTo As String
Private mTmpPathName As String
Private mFlagCurrent As String

Private showDetail As Boolean

Property Get isShowDetail()
   isShowDetail = showDetail
End Property


Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get DateFrom() As String
   DateFrom = mDateFrom
End Property

Public Property Get DateTo() As String
   DateTo = mDateTo
End Property

Public Property Get TmpPathName() As String
   TmpPathName = mTmpPathName
End Property

Public Property Get FlagCurrent() As String
   FlagCurrent = mFlagCurrent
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

Private Sub chkNow_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim now As String
   now = DateTime.Date
   Dim content() As String
   content = Split(now, "/")
      
   If Len(content(0)) < 2 Then content(0) = "0" & content(0)
   If Len(content(1)) < 2 Then content(1) = "0" & content(1)
   now = content(0) + "/" + content(1) + "/" + content(2)
   
'MskDate(1).Text = now
 If chkNow.value = 1 Then
   mskDate(0).Text = now
 Else
   mskDate(0).Text = "__/__/____"
 End If
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkNow_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
   Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName

   If PathName = "" Then

   Else
      mTmpPathName = PathName
      txtBrown.Text = mTmpPathName
      'Unload Me

   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub cmdBrown_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Call SelectFile

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdBrown_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Unload Me
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   If mskDate(0).Text = gConstMskDate Then
      If mskDate(1).Text = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblDateFrom.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      Else
         mskDate(0).Text = mskDate(1).Text
      End If
   Else
      If mskDate(1).Text = gConstMskDate Then
         mskDate(1).Text = mskDate(0).Text
      End If
   End If
   
   If Trim$(txtBrown.Text) = "" Then
      Call GetResMsg(0, "กรุณาเลือก Path ที่ต้องการจัดเก็บ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdBrown.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkCurrent.value = Checked Then
      mFlagCurrent = ACTIVE_CODE
   Else
      mFlagCurrent = CANCEL_CODE
   End If
   
   Unload Me
   
   'Call SelectFile
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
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
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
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


Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

