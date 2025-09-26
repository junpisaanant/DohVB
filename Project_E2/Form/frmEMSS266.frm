VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS266 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "บันทึกช่วงเข้าซ่อม"
   ClientHeight    =   2445
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8130
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2445
   ScaleWidth      =   8130
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   2355
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   7980
      Begin VB.OptionButton optUse 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชำรุด/ไม่มีมิเตอร์"
         Height          =   255
         Index           =   1
         Left            =   2700
         TabIndex        =   23
         Top             =   1230
         Width           =   1665
      End
      Begin VB.OptionButton optUse 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งานได้"
         Height          =   255
         Index           =   0
         Left            =   1665
         TabIndex        =   21
         Top             =   1230
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   1665
         TabIndex        =   6
         Top             =   1560
         Width           =   6225
         _ExtentX        =   10980
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtMeter 
         Height          =   315
         Left            =   5670
         TabIndex        =   5
         Top             =   1170
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   7
         MaxValue        =   0
         MaxLength       =   9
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
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5670
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   480
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2805
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   480
         Width           =   315
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   225
         TabIndex        =   11
         Top             =   1950
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   6675
         TabIndex        =   9
         Top             =   1950
         Width           =   1215
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   5385
         TabIndex        =   8
         Top             =   1950
         Width           =   1215
      End
      Begin EMS.SmartTextBox txtHour 
         Height          =   315
         Left            =   1665
         TabIndex        =   4
         Top             =   840
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   24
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
      Begin EMS.SmartTextBox txtDohName 
         Height          =   315
         Left            =   4530
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   105
         Width           =   3405
         _ExtentX        =   6006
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1665
         TabIndex        =   0
         Top             =   480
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
         Index           =   1
         Left            =   4530
         TabIndex        =   2
         Top             =   480
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDohNo 
         Height          =   315
         Left            =   1665
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   105
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         Alignment       =   2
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
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   6675
         TabIndex        =   10
         Top             =   1950
         Width           =   1215
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สภาพมิเตอร์"
         Height          =   195
         Left            =   765
         TabIndex        =   24
         Top             =   1230
         Width           =   855
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "มิเตอร์เลิกงาน"
         Height          =   195
         Left            =   4530
         TabIndex        =   22
         Top             =   1230
         Width           =   1005
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   945
         TabIndex        =   19
         Top             =   1575
         Width           =   675
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชั่วโมง"
         Height          =   195
         Left            =   2610
         TabIndex        =   18
         Top             =   900
         Width           =   450
      End
      Begin VB.Label lblEndDate 
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   4275
         TabIndex        =   17
         Top             =   525
         Width           =   180
      End
      Begin VB.Label lblCode 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   195
         Left            =   60
         TabIndex        =   16
         Top             =   120
         Width           =   1560
      End
      Begin VB.Label lblName 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อเครื่องจักรกล"
         Height          =   195
         Left            =   3345
         TabIndex        =   15
         Top             =   120
         Width           =   1110
      End
      Begin VB.Label lblStartDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่เข้าซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   765
         TabIndex        =   14
         Top             =   480
         Width           =   855
      End
      Begin VB.Label lblR 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จอดเสีย (R)"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   810
         TabIndex        =   13
         Top             =   885
         Width           =   810
      End
   End
End
Attribute VB_Name = "frmEMSS266"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS266"
Private Const SCREEN_ID As String = "EMSS266"
Private Const TITLE_NAME As String = "บันทึกช่วงเข้าซ่อม"
Private mCancel  As Boolean
Private mDohNo As String
Private mDohName As String
Private mDohId As String
Private mMeterStatus As String

Private mOilType As String
Private mYear As String
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mMonth As String

Private m_OPTION_STATUS As Boolean
Public Property Let month(val As String)
   mMonth = val
End Property
Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property
Public Property Get Cancel() As Boolean
   Cancel = mCancel
End Property
Public Property Let DOHNO(val As String)
   mDohNo = val
End Property

Public Property Let DOHNAME(val As String)
   mDohName = val
End Property
Public Property Let DOHID(val As String)
   mDohId = val
End Property

Public Property Let METER_STATUS(val As String)
   mMeterStatus = val
End Property
Public Property Let YEAR(val As String)
   mYear = val
End Property

Public Property Let OIL_TYPE(val As String)
   mOilType = val
End Property
'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

'===============================================================================

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   bFromLoad = True
   
   Dim i As Integer
   For i = cmdDate.LBound To cmdDate.UBound
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next

   cmdSave.Visible = False
   cmdCancel.Visible = False
   
   txtDohNo.Text = mDohNo
   txtDohName.Text = mDohName
   
   mCancel = True
   Call SetButton(Ready)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   optUse(0).value = True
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


'===============================================================================

'=================================== Button ===================================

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call SetButton(edit)
   
   mLock.UnlockUI
   
   mskDate(0).SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
   If Not Validate_Data Then GoTo BEFORE_EXIT
   If Not InsEC1Repair Then GoTo BEFORE_EXIT
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
  Validate_Data = False
   Dim tmp As String
   Dim tmp2 As String
   If Not Validate_Date(mskDate(0), True, , "วันที่เข้าซ่อม", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   tmp = Mid$(mskDate(0).Text, 4, 2)
   tmp2 = Right$(mskDate(0).Text, 4)
   If tmp <> mMonth Or tmp2 <> mYear Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่เข้าซ่อม "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1), True, , "วันที่เข้าซ่อม (ถึง)", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   tmp = Mid$(mskDate(1).Text, 4, 2)
   tmp2 = Right$(mskDate(1).Text, 4)
   If tmp <> mMonth Or tmp2 <> mYear Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "วันที่เข้าซ่อม (ถึง) "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   
   If Not ValidateDateFromTo(mskDate(0), mskDate(1), "วันที่เข้าซ่อม", "วันที่เข้าซ่อม(ถึง)", False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtHour.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "จอดเสีย (R) "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtHour.Enabled Then txtHour.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(Trim$(txtHour.Text)) Or val(Trim$(txtHour.Text)) < 7 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "จอดเสีย (R) "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtHour.Enabled Then txtHour.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtMeter.Text) = "" Then txtMeter.Text = "0"
   
   If Not optUse(0).value And Not optUse(1).value Then
      Call GetResMsg(0, GetMsg(Missing_Data, "สภาพมิเตอร์ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If optUse(0).Enabled Then optUse(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validata_Data")
   Err.Raise gErrhandler.LastErrNo, "Validata_Data", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SetButton(Ready)
   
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
Private Sub SetButton(mode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   Select Case mode
      Case Ready:
         cmdEdit.Visible = True
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         mskDate(0).Enabled = False
         mskDate(1).Enabled = False
         cmdDate(0).Enabled = False
         cmdDate(1).Enabled = False
         optUse(0).Enabled = False
         optUse(1).Enabled = False
         optUse(0).value = False
         optUse(1).value = False
         txtHour.Locked = True
         txtMeter.Locked = True
         txtRemark.Locked = True
         txtHour.Text = ""
         txtMeter.Text = "0"
         txtRemark.Text = ""
         mskDate(0).Text = ClearMskEd(mskDate(0))
         mskDate(1).Text = ClearMskEd(mskDate(1))
      Case edit:
         cmdEdit.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         mskDate(0).Enabled = True
         mskDate(1).Enabled = True
         cmdDate(0).Enabled = True
         cmdDate(1).Enabled = True
         optUse(0).Enabled = True
         optUse(1).Enabled = True
         txtHour.Locked = False
         txtMeter.Locked = False
         txtRemark.Locked = False
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function InsEC1Repair(Optional CONFIRM_REPAIR_FLAG As String = "N") As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sMeterStatus As String
   Dim retCOde As Long
   Dim pMsgDetail As String
   InsEC1Repair = False
   pSASD = gSASc.SASDAlloc
   
   If optUse(0).value Then
      sMeterStatus = "Y"
   ElseIf optUse(1).value Then
      sMeterStatus = "N"
   Else
      sMeterStatus = ""
   End If
   mOilType = "3"
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "CONFIRM_REPAIR_FLAG", CONFIRM_REPAIR_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "IN_YEAR", mYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "MONTH", mMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "DOH_ID", mDohId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FROM_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "TO_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "METER_STATUS", sMeterStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "METER_END_OF_DAY", Trim$(txtMeter.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OIL_TYPE", mOilType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", Trim$(txtRemark.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_InsEC1Repair", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCOde = gSASc.SASDGetValue(rcode, RET_CODE)
   
   If retCOde = RET_ERROR_CUSTOM And gSASc.SASDGetValue(rcode, "CONFIRM_REPAIR_FLAG") <> "" Then
      pMsgDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
      If MsgBox(pMsgDetail, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION, , , True) = vbNo Then GoTo BEFORE_EXIT
      Call CallSASDFree(gSASc, pSASD, rcode)
      InsEC1Repair = InsEC1Repair("Y")
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   mCancel = False
   InsEC1Repair = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsEC1Repair")
   Err.Raise gErrhandler.LastErrNo, "InsEC1Repair", gErrhandler.LastErrMsg
End Function
Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskDate_GotFocus(Index As Integer)
   Call SetHighLightMaskEdBox(mskDate(Index))
End Sub

Private Sub optUse_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If optUse(0).value Then
      txtMeter.Locked = False
   Else
      txtMeter.Text = "0"
      txtMeter.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "optUse_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
