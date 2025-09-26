VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS232_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   1965
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7140
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1965
   ScaleWidth      =   7140
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdToFile 
      Caption         =   "..."
      Height          =   320
      Left            =   5880
      TabIndex        =   7
      Top             =   840
      Width           =   375
   End
   Begin EMS.SmartTextBox txtToFile 
      Height          =   315
      Left            =   1120
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   840
      Width           =   4575
      _ExtentX        =   8070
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
      Id              =   ""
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
   Begin VB.CheckBox chkCurrent 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ข้อมูลปัจจุบัน"
      Height          =   375
      Left            =   5520
      TabIndex        =   5
      Top             =   320
      Width           =   1215
   End
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Index           =   1
      Left            =   4800
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   360
      Width           =   315
   End
   Begin VB.CommandButton cmdDate 
      Height          =   300
      Index           =   0
      Left            =   2280
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   315
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Index           =   1
      Left            =   3600
      TabIndex        =   3
      Top             =   360
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin MSMask.MaskEdBox mskDate 
      Height          =   300
      Index           =   0
      Left            =   1125
      TabIndex        =   1
      Top             =   360
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      Mask            =   "##/##/####"
      PromptChar      =   "_"
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   2160
      TabIndex        =   9
      Top             =   1320
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   3600
      TabIndex        =   10
      Top             =   1320
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   240
      Top             =   1320
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Label lblToFile 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      Caption         =   "ไฟล์ "
      ForeColor       =   &H00FF0000&
      Height          =   195
      Left            =   705
      TabIndex        =   11
      Top             =   885
      Width           =   345
   End
   Begin VB.Label lblFromDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "ตั้งแต่วันที่"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   400
      Width           =   795
   End
   Begin VB.Label lblToDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000014&
      Caption         =   "ถึงวันที่"
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   2880
      TabIndex        =   0
      Top             =   405
      Width           =   585
   End
End
Attribute VB_Name = "frmEMSS232_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS232_2"
Private Const SCREEN_ID = "EMSS232_2"
Private Const TITLE_NAME = "เงื่อนไขการนำลงไฟล์"
Private mOk As Boolean

Private ValidateEqTypeCodeFlag As Boolean
Private mEqTypeCode As String
Private mRentGroupCodeFrom As String
Private mRentGroupCodeTo As String

Private mSrhFlag As String
Private mFromDate As String
Private mToDate As String
Private mFlagOk As Boolean
Private mToFile As String

Private mFileName As String

Private Const CONST_FLAG_C = "C" ' ปัจจุบัน
Private Const CONST_FLAG_B = "B" ' ช่วงวันที่

Private mIsInside As Boolean
Public Property Get OK() As Boolean
   OK = mOk
End Property

Public Property Get IsInSide() As Boolean
   IsInSide = mIsInside
End Property


Public Property Get gSRH_FLAG() As String
   gSRH_FLAG = mSrhFlag
End Property
Public Property Get gFROM_DATE() As String
   gFROM_DATE = mFromDate
End Property

Public Property Get gTO_DATE() As String
   gTO_DATE = mToDate
End Property

Public Property Get gTO_FILE() As String
   gTO_FILE = mToFile
End Property

Private Sub chkCurrent_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkCurrent.value = Checked Then
      mSrhFlag = CONST_FLAG_C
      lblFromDate.ForeColor = &H80000012
      lblToDate.ForeColor = &H80000012
      mskDate(0).Text = gConstMskDate
      mskDate(1).Text = gConstMskDate
      mskDate(0).Enabled = False
      mskDate(1).Enabled = False
      cmdDate(0).Enabled = False
      cmdDate(1).Enabled = False
   Else
      mSrhFlag = CONST_FLAG_B
      lblFromDate.ForeColor = &HFF0000
      lblToDate.ForeColor = &HFF0000
      mskDate(0).Enabled = True
      mskDate(1).Enabled = True
      cmdDate(0).Enabled = True
      cmdDate(1).Enabled = True

   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkCurrent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   mIsInside = True
   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdOk_Click()
On Error GoTo ErrHandle
   mFlagOk = False

   Call ValidateAll

   If chkCurrent.value = Unchecked Then
      mFromDate = mskDate(0).Text
      mToDate = mskDate(1).Text
   End If

   If mFlagOk Then
      mToFile = Trim$(txtToFile.Text)
      mIsInside = False
      Unload Me
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdPath_Click()

End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "Csv(*.csv)|*.csv"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowOpen
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
      mFileName = PathName
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub


Private Sub cmdToFile_Click()
   Call SelectFile
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   mOk = False
   mIsInside = True
   
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   chkCurrent.value = Unchecked
   mSrhFlag = CONST_FLAG_B
   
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



Private Sub ValidateAll()
On Error GoTo ErrHandle

   If chkCurrent.value = Unchecked Then
      If mskDate(0) = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblFromDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If

      If Not Validate_Date(mskDate(0).Text, True, , lblFromDate.Caption, True, False) Then
         mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If

      If mskDate(1) = gConstMskDate Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblToDate.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Not Validate_Date(mskDate(1).Text, True, , lblToDate.Caption, True, False) Then
         mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If txtToFile.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblToFile.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtToFile.Enabled Then txtToFile.SetFocus
      GoTo BEFORE_EXIT
   End If

   mFlagOk = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateAll")
   Err.Raise gErrhandler.LastErrNo, "ValidateAll", gErrhandler.LastErrMsg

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
