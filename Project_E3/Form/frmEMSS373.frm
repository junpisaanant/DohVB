VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS373 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาแผนบริการหล่อลื่น"
   ClientHeight    =   1980
   ClientLeft      =   4155
   ClientTop       =   4020
   ClientWidth     =   8205
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1980
   ScaleWidth      =   8205
   Begin VB.CommandButton cmdOK 
      Caption         =   "ยืนยัน"
      Height          =   300
      Left            =   120
      TabIndex        =   15
      Top             =   1620
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   6960
      TabIndex        =   14
      Top             =   1620
      Width           =   1100
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   1485
      Left            =   60
      TabIndex        =   2
      Top             =   60
      Width           =   8055
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   1815
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   960
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4170
         TabIndex        =   1
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtDohNo 
         Height          =   315
         Left            =   1860
         TabIndex        =   0
         TabStop         =   0   'False
         Top             =   240
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   6270
         TabIndex        =   5
         Top             =   240
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   570
         TabIndex        =   8
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtT_Meter 
         Height          =   315
         Left            =   3270
         TabIndex        =   10
         Top             =   960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   999999999
         MaxLength       =   9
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
      Begin EMS.SmartTextBox txtEditMeter 
         Height          =   315
         Left            =   6270
         TabIndex        =   12
         Top             =   960
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtLastMeterDate 
         Height          =   315
         Left            =   2520
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   600
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin VB.Label lblLastMeterDate 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่แก้ไขข้อมูลมิเตอร์ครั้งหลังสุด"
         Height          =   195
         Left            =   120
         TabIndex        =   17
         Top             =   630
         Width           =   2295
      End
      Begin VB.Label lblEditMeter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์สะสมที่แก้ไข"
         Height          =   195
         Left            =   4860
         TabIndex        =   13
         Top             =   990
         Width           =   1335
      End
      Begin VB.Label lblT_Meter 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "มิเตอร์สะสม"
         Height          =   195
         Left            =   2370
         TabIndex        =   11
         Top             =   990
         Width           =   825
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         Height          =   195
         Left            =   120
         TabIndex        =   9
         Top             =   990
         Width           =   315
      End
      Begin VB.Label lblModel 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   195
         Left            =   5970
         TabIndex        =   6
         Top             =   270
         Width           =   210
      End
      Begin VB.Label lblMake 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   195
         Left            =   3795
         TabIndex        =   3
         Top             =   270
         Width           =   300
      End
      Begin VB.Label lblDohNo 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   195
         Left            =   120
         TabIndex        =   4
         Top             =   270
         Width           =   1560
      End
   End
End
Attribute VB_Name = "frmEMSS373"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "แก้ไขข้อมูลมิเตอร์สะสม"
Private Const MODULE_NAME As String = "frmEMSS373"
Private mLock As clsLockUI

Private mDohNo As String
Private mDohID As String
Private mPlanID As String
Private mSuccess As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Let DohNo(str As String)
   mDohNo = Format_Machine(str, False)
End Property

Public Property Let PlanID(id As String)
   mPlanID = id
End Property

Public Property Get Success() As Boolean
   Success = mSuccess
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)

   Call InitForm_Style(Me, True, True)
   Call InitData
   Call SetTabIndex
   Call SetInitControlProperty
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS373 = Nothing
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not InsertEditMeter Then
      GoTo BEFORE_EXIT
   End If
   
   mSuccess = True
   Unload Me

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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   mSuccess = False
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)
   Me.enabled = True
   If mskDate.enabled Then
      mskDate.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   
   If Not GetEquipInfo Then
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskDate.TabIndex = Index
   Index = Index + 1
   cmdDate.TabIndex = Index
   Index = Index + 1
   txtEditMeter.TabIndex = Index
   Index = Index + 1
   cmdOK.TabIndex = Index
   Index = Index + 1
   cmdClose.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle

   txtDohNo.enabled = False
   txtMakeName.enabled = False
   txtModelName.enabled = False
   txtLastMeterDate.enabled = False
   mskDate.enabled = True
   cmdDate.enabled = True
   txtT_Meter.enabled = False
   txtEditMeter.enabled = True
   
   txtT_Meter.InputStyle = eNumberHasComma
   txtEditMeter.InputStyle = eNumberHasComma
   txtEditMeter.MaxValue = 999999999

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Function GetEquipInfo() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String

   GetEquipInfo = False
   
   strServiceName = "E3_GetEquipInfo"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", mDohNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mDohID = SASDGetValue(gSASc, lngSout, "DOH_ID")
   txtDohNo.Text = Format_Machine(SASDGetValue(gSASc, lngSout, "DOH_NO"))
   txtMakeName.Text = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   txtModelName.Text = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   txtLastMeterDate.Text = ThaiDate(SASDGetValue(gSASc, lngSout, "LAST_METER_DATE"))
   
   GetEquipInfo = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipInfo")
   err.Raise gErrhandler.LastErrNo, "GetEquipInfo", gErrhandler.LastErrMsg
End Function

Private Function GetMeterAmass() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim tmp As String
   Dim mYearMonth As String
   Dim mDay As String

   GetMeterAmass = False
   
   strServiceName = "E3_GetMeterAmass"

   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT
   End If
   
   tmp = Replace(mskDate.Text, "/", "")
   mYearMonth = Right(tmp, 4) & mID(tmp, 3, 2)
   mDay = Left(tmp, 2)
   
   If Not SASDAddVar(gSASc, lngSin, "YEAR_MONTH", mYearMonth) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "D_DAY", mDay) Then
      GoTo BEFORE_EXIT
   End If

   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, False) Then
      txtT_Meter.Text = "0"
      GoTo BEFORE_EXIT
   End If
   
   txtT_Meter.Text = Format_Number(SASDGetValue(gSASc, lngSout, "T_METER"), 0, True)
   
   GetMeterAmass = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetMeterAmass")
   err.Raise gErrhandler.LastErrNo, "GetMeterAmass", gErrhandler.LastErrMsg
End Function

Private Function InsertEditMeter() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   InsertEditMeter = False
   
   strServiceName = "E3_InsEditMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", mDohID) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "EDIT_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "EDIT_METER", Format_Number(Trim$(txtEditMeter.Text), 0, False)) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "T_METER", IIf(Len(Trim$(txtT_Meter.Text)) = 0, Format_Number(Trim$(txtT_Meter.Text), 0, False), "0")) Then
      GoTo BEFORE_EXIT:
   End If
   If Not SASDAddVar(gSASc, lngSin, "PLAN_ID", mPlanID) Then
      GoTo BEFORE_EXIT:
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_RPT) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertEditMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertEditMeter")
   err.Raise gErrhandler.LastErrNo, "InsertEditMeter", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Date(mskDate.Text, True, , , False) Then
      txtT_Meter.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not GetMeterAmass Then
      GoTo BEFORE_EXIT
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Not Validate_Date(mskDate.Text, True, , "วันที่") Then
      Me.enabled = True
      If mskDate.enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEditMeter.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "มิเตอร์สะสมที่แก้ไข"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtEditMeter.enabled Then
         txtEditMeter.SetFocus
      End If
      GoTo BEFORE_EXIT
   ElseIf Not IsNumeric(txtEditMeter.Text) Then
      MsgBox GetMsg(Invalid_Data, "มิเตอร์สะสมที่แก้ไข"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtEditMeter.enabled Then
         txtEditMeter.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
