VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS432 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "กำหนดครบการซ่อมตามเวลา รายเครื่องจักรกล"
   ClientHeight    =   5970
   ClientLeft      =   2355
   ClientTop       =   1905
   ClientWidth     =   10155
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5970
   ScaleWidth      =   10155
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdDelete_Detail 
      Caption         =   "ลบ"
      Height          =   330
      Left            =   2640
      TabIndex        =   6
      Top             =   5580
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit_Detail 
      Caption         =   "แก้ไข"
      Height          =   330
      Left            =   1440
      TabIndex        =   5
      Top             =   5580
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd_Detail 
      Caption         =   "เพิ่ม"
      Height          =   330
      Left            =   180
      TabIndex        =   4
      Top             =   5580
      Width           =   1100
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame3"
      Height          =   675
      Left            =   30
      TabIndex        =   15
      Top             =   0
      Width           =   10095
      Begin VB.CommandButton cmdFindDoh_No 
         Caption         =   "..."
         Height          =   330
         Left            =   2130
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   300
         Width           =   375
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   7260
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   300
         Width           =   2415
         _ExtentX        =   4260
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   250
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   2550
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   250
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
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   4890
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   300
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   250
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
      Begin MSMask.MaskEdBox MskMachine 
         Height          =   330
         Left            =   810
         TabIndex        =   0
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   195
         Left            =   4890
         TabIndex        =   22
         Top             =   60
         Width           =   210
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   195
         Left            =   2580
         TabIndex        =   20
         Top             =   60
         Width           =   300
      End
      Begin VB.Label lblModelID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   525
         TabIndex        =   17
         Top             =   60
         Width           =   1560
      End
      Begin VB.Label lblMan1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "(มิเตอร์หน้าปัด) มิเตอร์สะสม ปัจจุบัน"
         Height          =   195
         Left            =   7185
         TabIndex        =   16
         Top             =   60
         Width           =   2490
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4815
      Left            =   30
      TabIndex        =   11
      Top             =   720
      Width           =   10095
      Begin GridEX20.GridEX grdEX 
         Height          =   3135
         Left            =   60
         TabIndex        =   1
         Top             =   240
         Width           =   9975
         _ExtentX        =   17595
         _ExtentY        =   5530
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   7
         Column(1)       =   "frmEMSS432.frx":0000
         Column(2)       =   "frmEMSS432.frx":0100
         Column(3)       =   "frmEMSS432.frx":01F8
         Column(4)       =   "frmEMSS432.frx":030C
         Column(5)       =   "frmEMSS432.frx":0424
         Column(6)       =   "frmEMSS432.frx":052C
         Column(7)       =   "frmEMSS432.frx":0630
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS432.frx":073C
         FormatStyle(2)  =   "frmEMSS432.frx":081C
         FormatStyle(3)  =   "frmEMSS432.frx":0978
         FormatStyle(4)  =   "frmEMSS432.frx":0A28
         FormatStyle(5)  =   "frmEMSS432.frx":0ADC
         FormatStyle(6)  =   "frmEMSS432.frx":0BB4
         ImageCount      =   0
         PrinterProperties=   "frmEMSS432.frx":0C6C
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   1335
         Left            =   840
         TabIndex        =   12
         Top             =   3420
         Width           =   8055
         Begin VB.CommandButton cmdFindSystem 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   330
            Left            =   1680
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   420
            Width           =   375
         End
         Begin EMS.SmartTextBox txtEq_System_Name 
            Height          =   315
            Left            =   2100
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   420
            Width           =   4335
            _ExtentX        =   7646
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtMonitor_Cycle 
            Height          =   315
            Left            =   2040
            TabIndex        =   3
            Top             =   840
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   6
            MaxValue        =   999999999
            MaxLength       =   11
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
         Begin EMS.SmartTextBox txtEq_System_Code 
            Height          =   315
            Left            =   1080
            TabIndex        =   2
            Top             =   420
            Width           =   555
            _ExtentX        =   979
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   3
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
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ก.ม./ช.ม./วัน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3660
            TabIndex        =   18
            Top             =   900
            Width           =   1155
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสระบบ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   240
            TabIndex        =   14
            Top             =   420
            Width           =   795
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "กำหนดบริการครั้งถัดไป"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   300
            TabIndex        =   13
            Top             =   900
            Width           =   1695
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   330
      Left            =   8880
      TabIndex        =   7
      Top             =   5580
      Width           =   1100
   End
End
Attribute VB_Name = "frmEMSS432"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME As String = "frmEMSS432"
Private Const TITLE_NAME = "กำหนดครบการซ่อมตามเวลา รายเครื่องจักรกล"
Private Const SCREEN_ID = "EMSS432"

Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mLock As clsLockUI

Private Const CONST_COL_COUNT = 8
Private Const CONST_EQ_SYSTEM_CODE = 0 '[n] รหัสระบบ
Private Const CONST_EQ_SYSTEM_NAME = 1 '[n] ชื่อระบบ
Private Const CONST_MONITOR_CYCLE = 2 '[n]  รอบ
Private Const CONST_NEXT_METER = 3 '[n]  มิเตอร์ที่ครบกำหนด
Private Const CONST_RESULT_METER = 4 '[n]  ระยะที่เหลือ มิเตอร์สะสม - มิเตอร์ที่ครบกำหนด
Private Const CONST_UPDATE_USER = 5 '[n] ผู้แก้ไข
Private Const CONST_UPDATE_DATETIME = 6 '[n]   วันที่แก้ไข
Private Const CONST_EQ_SYSTEM_ID = 7 '[n]   ID ระบบ

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Dim blncmdAdd_Detail As Boolean
Dim blncmdEdit_Detail As Boolean
Dim blncmdDelete_Detail As Boolean


Private mScreenDetailMode As TypeMode


Private Sub cmdAdd_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

 mScreenDetailMode.Mode = Add
 Call ClearData_Detail
 Call Case_AddData(True)
 Call Lock_ForEdit(True, False, True, True, True, True)
 mLock.UnlockUI
 If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Detail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Insert_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim in_DOH_ID As String, in_EQ_SYSTEM_ID As String
Dim in_MODEL_ID As String, in_NEXT_METER As String
Dim mServiceName As String
Insert_ToDB = False

in_DOH_ID = Trim$(MskMachine.tag)
in_EQ_SYSTEM_ID = Trim$(txtEq_System_Code.tag)
in_MODEL_ID = Trim$(txtModelName.tag)
in_NEXT_METER = Format_Number(Trim$(txtMonitor_Cycle.Text), 0, False)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "MODEL_ID", in_MODEL_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "NEXT_METER", in_NEXT_METER) Then GoTo BEFORE_EXIT

mServiceName = "E4_InsRepairSchedule"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Add_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Or val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Add_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Add_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Insert_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String, sDataThai As String
Dim in_DOH_ID As String, in_EQ_SYSTEM_ID As String
Dim in_NEXT_METER As String
Dim mServiceName As String
Update_ToDB = False

in_DOH_ID = Trim$(MskMachine.tag)
in_EQ_SYSTEM_ID = Trim$(txtEq_System_Code.tag)
in_NEXT_METER = Format_Number(Trim$(txtMonitor_Cycle.Text), 0, False)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "NEXT_METER", in_NEXT_METER) Then GoTo BEFORE_EXIT


mServiceName = "E4_UpdRepairSchedule"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(edit_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(edit_Data_Fail, vbNewLine & sDataThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(edit_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Update_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim in_DOH_ID As String, in_EQ_SYSTEM_ID As String
Dim sMsgThai As String
Dim sDataThai As String

Dim mServiceName As String
Delete_ToDB = False

in_DOH_ID = Trim$(MskMachine.tag)
in_EQ_SYSTEM_ID = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_SYSTEM_ID))

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_ID", in_DOH_ID) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_SYSTEM_ID", in_EQ_SYSTEM_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_DelRepairSchedule"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DUPLICATE_DATA Or val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sMsgThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Delete_Data_Fail, vbNewLine & sMsgThai), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, GetMsg(Delete_Data_Fail), sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Delete_ToDB = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function


Private Sub Lock_ForEdit(blnLock As Boolean, ByVal EnabledCmdAdd As Boolean, ByVal EnabledCmdEdit As Boolean, ByVal EnabledCmdDelete As Boolean, Optional ByVal EnabledSystem As Boolean = False, Optional ByVal PressKeyCmdAdd As Boolean = False)
On Error GoTo ErrHandle

cmdAdd_Detail.Enabled = EnabledCmdAdd And blncmdAdd_Detail   'cBoolTag(cmdAdd_Detail.Tag)

If PressKeyCmdAdd Then
   cmdEdit_Detail.Enabled = EnabledCmdEdit
   cmdDelete_Detail.Enabled = EnabledCmdDelete
   cmdFindSystem.Enabled = EnabledSystem
Else
   cmdEdit_Detail.Enabled = EnabledCmdEdit And blncmdEdit_Detail   'cBoolTag(cmdEdit_Detail.Tag)
   cmdDelete_Detail.Enabled = EnabledCmdDelete And blncmdDelete_Detail  'cBoolTag(cmdDelete_Detail.Tag)
   cmdFindSystem.Enabled = EnabledSystem And blncmdEdit_Detail   'cBoolTag(cmdFindSystem.Tag)
End If
If Not blnLock Then
   txtEq_System_Code.Locked = True: txtEq_System_Code.TabStop = False
   txtMonitor_Cycle.Locked = True: txtMonitor_Cycle.TabStop = False
Else
   If EnabledSystem Then
      txtEq_System_Code.Locked = False: txtEq_System_Code.TabStop = True
   Else
      txtEq_System_Code.Locked = True: txtEq_System_Code.TabStop = False
   End If
   txtMonitor_Cycle.Locked = False: txtMonitor_Cycle.TabStop = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Lock_ForEdit")
   err.Raise gErrhandler.LastErrNo, "Lock_ForEdit", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim iRow As Long
Dim sMajor_ID As String
Dim Errcode As Long

'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   mScreenDetailMode.Mode = Ready
   Call Case_AddData(False)
   Call ClearData_Detail
   If mCArray.ItemCount > 0 Then grdEX.row = 1
   Call FillData
   mLock.UnlockUI
   If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus
   GoTo BEFORE_EXIT
End If

'************** Mode Delete **********
If grdEX.row > 0 Then
   If mCArray.ItemCount > 0 Then
      iRow = grdEX.row
      If MsgBox(GetMsg(Delete_Data_Confirm, "รหัสระบบ " & mCArray.data(iRow, CONST_EQ_SYSTEM_CODE) & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         If Not Delete_ToDB Then GoTo BEFORE_EXIT
         Call ClearData_Detail
         If Not LoadData(Errcode) Then GoTo BEFORE_EXIT
         Call Chk_Enable_Master(Errcode)
         mScreenDetailMode.Mode = Ready
         If grdEX.ItemCount <> 0 Then
           grdEX.row = iRow
         End If
         Call FillData
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Detail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Detail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim iResult As Long
Dim sCode As String
Dim Errcode As Long

'************** Mode add **********
If mScreenDetailMode.Mode = Add Then
   If Not Validate_Detail(True) Then GoTo BEFORE_EXIT
   If Not Insert_ToDB Then GoTo BEFORE_EXIT
   If Not LoadData(Errcode) Then GoTo BEFORE_EXIT
   Call ClearData_Detail
   mLock.UnlockUI
   If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus
   GoTo BEFORE_EXIT
Else
   sCode = mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_SYSTEM_CODE)
   '************** Mode Edit **********
   If Not Validate_Detail(False) Then GoTo BEFORE_EXIT
   If MsgBox(GetMsg(Edit_Data_Confirm, "รหัสระบบ " & sCode & " "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not Update_ToDB Then GoTo BEFORE_EXIT
   If Not LoadData(Errcode) Then GoTo BEFORE_EXIT
   Call Chk_Enable_Master(Errcode)
   mScreenDetailMode.Mode = Ready
   iResult = mCArray.FindItem(CONST_EQ_SYSTEM_CODE, sCode)
   If iResult <> 0 Then
      grdEX.row = iResult
   End If
   Call FillData
   mLock.UnlockUI
   If grdEX.Enabled Then grdEX.SetFocus
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Detail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Detail(ByVal blncmdAdd As Boolean) As Boolean
On Error GoTo ErrHandle
Validate_Detail = False
 Dim sFormat As String
 Dim lngResult As Long
    
If Trim$(txtEq_System_Code.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "รหัสระบบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus
   GoTo BEFORE_EXIT
Else
   If blncmdAdd Then
      If Not Check_System_Code(txtEq_System_Code, "รหัสระบบ") Then
         mLock.UnlockUI
         If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not GetSysTem_Code Then
         mLock.UnlockUI
         If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If blncmdAdd Then
   lngResult = mCArray.FindItem(CONST_EQ_SYSTEM_CODE, Trim$(txtEq_System_Code.Text))
   If lngResult <> 0 Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รหัสระบบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
Else
   If Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_SYSTEM_CODE)) <> Trim$(txtEq_System_Code.Text) Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail, "รหัสระบบเปลี่ยน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtMonitor_Cycle.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "กำหนดบริการครั้งถัดไป"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtMonitor_Cycle.Enabled Then txtMonitor_Cycle.SetFocus
   GoTo BEFORE_EXIT
Else
   If CDbl(txtMonitor_Cycle.Text) <= CDbl(txtRemark.tag) Then
      MsgBox GetMsg(Invalid_Data, "กำหนดบริการครั้งถัดไป", " กำหนดบริการครั้งถัดไปต้องมากกว่ามิเตอร์สะสมปัจจุบัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMonitor_Cycle.Enabled Then
         txtMonitor_Cycle.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
End If

Validate_Detail = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Detail")
   err.Raise gErrhandler.LastErrNo, "Validate_Detail", gErrhandler.LastErrMsg
End Function

Private Function Check_System_Code(txtSys As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_System_Code = False
If Len(txtSys.Text) <> 3 Or Not IsNumeric(txtSys.Text) Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 3 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_System_Code = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetSysTem_Code() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long, lngInstr As Long
Dim sData As String
Dim in_EQ_SYSTEM_CODE As String
Dim pData(8) As String
Dim sMsgThai As String
Dim mServiceName As String
GetSysTem_Code = False

in_EQ_SYSTEM_CODE = Trim$(txtEq_System_Code.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_SYSTEM_CODE", in_EQ_SYSTEM_CODE) Then GoTo BEFORE_EXIT

mServiceName = "E4_GetEquipSystem"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "รหัสระบบ"
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   txtEq_System_Name.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_SYSTEM_ID")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_SYSTEM_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "EQ_SYSTEM_LEVEL")
pData(3) = SASDGetValue(gSASc, rcode, "STATUS")

If val(Trim$(pData(2))) = 1 Then
   sMsgThai = "รหัสระบบที่ระบุเป็นระบบหลัก"
   Call GetResMsg(0, GetMsg(Invalid_Data, "ระบบ", sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

If Trim$(pData(3)) = FLAG_N Then
   sMsgThai = "รหัสระบบถูกยกเลิกใช้งานแล้ว"
   Call GetResMsg(0, GetMsg(Invalid_Data, "ระบบ", sMsgThai), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

txtEq_System_Code.tag = Trim$(pData(0))
txtEq_System_Name.Text = Trim$(pData(1))

GetSysTem_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetSysTem_Code")
   err.Raise gErrhandler.LastErrNo, "GetSysTem_Code", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindDoh_No_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachine

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDoh_No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
   Dim sMachine As String
   
   frmEMSS_301.gCase = gConstCaseE5
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
               
      sMachine = frmEMSS_301.gDOH_NO
      MskMachine.Text = sMachine
      Unload frmEMSS_301
      mLock.UnlockUI
      If MskMachine.Enabled Then MskMachine.SetFocus
      SendKeys "{ENTER}"
   End If
   

BEFORE_EXIT:
   Unload frmEMSS_301
   Exit Sub
ErrHandle:
   Unload frmEMSS_301
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(ByRef Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngColCount As Long
Dim sData As String, sDataThai As String
Dim sMETER_LAST_T As String, sMETER_LAST_D As String
Dim pData() As String, pDataReturn() As String
Dim i As Long
Dim mServiceName As String
Dim blnEOF As Boolean
Dim in_doh_no As String

LoadData = False
mCArray.Clear

in_doh_no = Format_Machine(Trim$(MskMachine.Text), False)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_NO", in_doh_no) Then GoTo BEFORE_EXIT

mServiceName = "E4_LstRepairSchedule"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Errcode = RET_DATA_NOT_FOUND
   Call ClearData
   Call GetResMsg(0, GetMsg(No_Data_Found, "รายงานการปฏิบัติงานของเครื่องจักรกล"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   sDataThai = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, sDataThai, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(0, GetMsg(Load_Data_Fail), sData, vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

MskMachine.tag = SASDGetValue(gSASc, rcode, "DOH_ID")
txtMakeName.Text = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
txtModelName.Text = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
txtModelName.tag = SASDGetValue(gSASc, rcode, "MODEL_ID")
sMETER_LAST_T = Format_Number(SASDGetValue(gSASc, rcode, "METER_LAST_T"), 0, True)
sMETER_LAST_D = Format_Number(SASDGetValue(gSASc, rcode, "METER_LAST_D"), 0, True)

'txtRemark.Text = sMETER_LAST_T & "(" & sMETER_LAST_D & ")"
txtRemark.Text = FormatMeter(sMETER_LAST_T, sMETER_LAST_D)

txtRemark.tag = sMETER_LAST_T

lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
ReDim pDataReturn(lngColCount - 1) As String
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To lngRowCount - 1

   Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
   pData(CONST_EQ_SYSTEM_ID) = pDataReturn(0)
   pData(CONST_EQ_SYSTEM_CODE) = pDataReturn(1)
   pData(CONST_EQ_SYSTEM_NAME) = pDataReturn(2)
   pData(CONST_MONITOR_CYCLE) = pDataReturn(3)
   pData(CONST_NEXT_METER) = Format_Number(pDataReturn(4), 0, False)
   pData(CONST_RESULT_METER) = val(Format_Number(pDataReturn(4), 0, False)) - val(Format_Number(sMETER_LAST_T, 0, False))
   pData(CONST_RESULT_METER) = Format_Number(pData(CONST_RESULT_METER), 0, False)
   pData(CONST_UPDATE_USER) = pDataReturn(5)
   pData(CONST_UPDATE_DATETIME) = ThaiDate(pDataReturn(6))
   mCArray.Add pData

Next

mCGridEx.Rebind
LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearData()
On Error GoTo ErrHandle

MskMachine.tag = ""
txtMakeName.Text = ""
txtModelName.Text = ""
txtModelName.tag = ""
txtRemark.Text = ""
txtRemark.tag = ""

If mCArray.ItemCount > 0 Then
   mCArray.Clear
   mCGridEx.Rebind
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindSystem_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SelectID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindSystem_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectID()
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim strName As String
   
   frmEMSS411s.EQ_SYSTEM_LEVEL = "2"
   frmEMSS411s.show vbModal
   strID = frmEMSS411s.EQ_ID
   strCode = frmEMSS411s.EQ_Code
   strName = frmEMSS411s.EQ_Name
   Unload frmEMSS411s
   If Len(strID) = 0 Or Len(strCode) = 0 Or Len(strName) = 0 Then
      GoTo BEFORE_EXIT:
   End If
   txtEq_System_Code.Text = strCode
   txtEq_System_Code.tag = strID
   txtEq_System_Name.Text = strName
   mLock.UnlockUI
   If txtEq_System_Code.Enabled Then txtEq_System_Code.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectID")
   err.Raise gErrhandler.LastErrNo, "SelectID", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Me.Caption = TITLE_NAME & space(1) & "[" & mScreenNo & "]"

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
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

   mScreenNo = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdAdd_Detail.tag = "ADD"
   cmdEdit_Detail.tag = "EDIT"
   cmdDelete_Detail.tag = "DELETE"
   cmdFindDoh_No.tag = "SEARCH"

Call InitForm_Style(Me, True, True, True)
Call InitGrid
Call CenterForm(Me)
Call InitMaskMachine(MskMachine)
MskMachine.Enabled = cBoolTag(cmdFindDoh_No.tag)
blncmdAdd_Detail = cBoolTag(cmdAdd_Detail.tag)
blncmdEdit_Detail = cBoolTag(cmdEdit_Detail.tag)
blncmdDelete_Detail = cBoolTag(cmdDelete_Detail.tag)
Call Chk_Enable_Master(RET_DATA_NOT_FOUND)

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



Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mCArray Is Nothing Then Set mCArray = Nothing
If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
Set frmEMSS432 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อระบบ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รอบ(กม./ช.ม./วัน)", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กำหนดบริการครั้งต่อไป", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระยะที่เหลือ", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
m_TotalWidth = 13
   
Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Case_AddData(ByVal blnAdd As Boolean)
On Error GoTo ErrHandle
   If blnAdd Then
      cmdEdit_Detail.Caption = "ตกลง"
      cmdDelete_Detail.Caption = "ยกเลิก"
   Else
      cmdEdit_Detail.Caption = "แก้ไข"
      cmdDelete_Detail.Caption = "ลบ"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Case_AddData")
   err.Raise gErrhandler.LastErrNo, "Case_AddData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData_Detail()
On Error GoTo ErrHandle
   
   txtEq_System_Code.tag = ""
   txtEq_System_Code.Text = ""
   txtEq_System_Name.Text = ""
   txtMonitor_Cycle.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData_Detail")
   err.Raise gErrhandler.LastErrNo, "ClearData_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub grdEX_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If grdEX.ItemCount = 1 Then
   If mScreenDetailMode.Mode = Ready Then
      Call FillData
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdEX_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If grdEX.ItemCount > 1 Then
   If mScreenDetailMode.Mode = Ready Then
      Call FillData
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_Change()
On Error GoTo ErrHandle

Call ClearData
Call ClearData_Detail
Call Lock_ForEdit(False, False, False, False, False)
Call Case_AddData(False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskMachine)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskMachine_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
 Dim Errcode As Long
 Dim sFormat As String
 If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
    sFormat = gConstMachineFormat9
 Else 'นอกเงินทุน
    sFormat = gConstMachineFormat8
 End If
   
   
If KeyCode = vbKeyReturn Then
   If MskMachine.Text <> sFormat Then
      If Not Validate_MskMachine(MskMachine, True, "หมายเลขเครื่องจักรกล") Then
         GoTo BEFORE_EXIT
      Else
       '  If Not GetMachine_No Then GoTo BEFORE_EXIT
         If Not UpdatePlanEquipMeter Then GoTo BEFORE_EXIT 'update meter ก่อน
         If Not LoadData(Errcode) Then GoTo BEFORE_EXIT
         Call Chk_Enable_Master(Errcode)
         mScreenDetailMode.Mode = Ready
         Call Case_AddData(False)
         If grdEX.ItemCount > 0 Then grdEX.row = 1
         Call FillData
      End If
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskMachine_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdatePlanEquipMeter() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strNo As String

   UpdatePlanEquipMeter = False
   
   strServiceName = "E3_UpdPlanEquipMeter"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strNo = Format_Machine(MskMachine.Text, False)
      
   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", strNo) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   UpdatePlanEquipMeter = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePlanEquipMeter")
   err.Raise gErrhandler.LastErrNo, "UpdatePlanEquipMeter", gErrhandler.LastErrMsg
End Function

Private Sub FillData()
On Error GoTo ErrHandle
Dim sMachine As String, sMachineID As String
Dim sMajor_ID As String

If mCArray.ItemCount > 0 Then
   txtEq_System_Code.tag = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_SYSTEM_ID))
   txtEq_System_Code.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_SYSTEM_CODE))
   txtEq_System_Name.Text = Trim$(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_EQ_SYSTEM_NAME))
   txtMonitor_Cycle.Text = Format_Number(mCArray.data(grdEX.RowIndex(grdEX.row), CONST_NEXT_METER), 0, True)
   If mScreenDetailMode.Mode = Ready Then
      Call Lock_ForEdit(True, True, True, True, False)
   End If
Else
     Call ClearData_Detail
     If mScreenDetailMode.Mode = Ready Then
         Call Lock_ForEdit(False, True, False, False, False)
     End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub


Private Sub Chk_Enable_Master(ByVal Errcode As Long)
On Error GoTo ErrHandle

If Errcode = ERR_CODE_NO_DATA Or Errcode = RET_DATA_NOT_FOUND Then
   cmdAdd_Detail.Enabled = False
   cmdEdit_Detail.Enabled = False
   cmdDelete_Detail.Enabled = False
   cmdFindSystem.Enabled = False
Else
   If mCArray.ItemCount > 0 Then
      cmdAdd_Detail.Enabled = blncmdAdd_Detail    'cBoolTag(cmdAdd_Detail.Tag)
      cmdEdit_Detail.Enabled = blncmdEdit_Detail  'cBoolTag(cmdEdit_Detail.Tag)
      cmdDelete_Detail.Enabled = blncmdDelete_Detail  'cBoolTag(cmdDelete_Detail.Tag)
   Else
      cmdAdd_Detail.Enabled = blncmdAdd_Detail   'cBoolTag(cmdAdd_Detail.Tag)
      cmdEdit_Detail.Enabled = False
      cmdDelete_Detail.Enabled = False
      cmdFindSystem.Enabled = False
   End If
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Master")
   err.Raise gErrhandler.LastErrNo, "Chk_Enable_Master", gErrhandler.LastErrMsg
End Sub

Private Sub txtEq_System_Code_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEq_System_Name.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_System_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_System_Code_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_System_Code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_System_Code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_System_Code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If mScreenDetailMode.Mode = Add Then
         If Not Check_System_Code(txtEq_System_Code, "รหัสระบบ") Then
            GoTo BEFORE_EXIT
         End If
         If Not GetSysTem_Code Then
            GoTo BEFORE_EXIT
         End If
       End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_System_Code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMonitor_Cycle_GotFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtMonitor_Cycle, 0, False)
Call SetHighLightTextBox(txtMonitor_Cycle)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMonitor_Cycle_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMonitor_Cycle_LostFocus()
On Error GoTo ErrHandle

Call SetReplaceFormatNumberTextBox(txtMonitor_Cycle, 0, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMonitor_Cycle_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetMachine_No() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(7) As String
Dim sDoh_No As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetMachine_No = False
sMsgThai = "ไม่สามารถเลือกเครื่องจักรกลนี้ได้ เนื่องจาก"

sDoh_No = Trim$(Replace(MskMachine.Text, "-", ""))

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "3") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

mServiceName = "E4_GetRepairReqEquip"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   Call ClearData
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " หมายเลขเครื่องจักรกลในศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Or val(sData) = RET_DUPLICATE_DATA Then
   sMsgThai = sMsgThai & vbNewLine & gSASc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, sMsgThai, , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "DOH_ID")
pData(1) = SASDGetValue(gSASc, rcode, "DOH_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "EQ_MAKE_NAME")
pData(3) = SASDGetValue(gSASc, rcode, "EQ_MODEL_NAME")
pData(4) = SASDGetValue(gSASc, rcode, "ENGINE_NUM")
pData(5) = SASDGetValue(gSASc, rcode, "CHASSIS_NUM")
pData(6) = SASDGetValue(gSASc, rcode, "ORG_CODE") & "-" & SASDGetValue(gSASc, rcode, "ORG_SUBCODE")
pData(7) = SASDGetValue(gSASc, rcode, "RENT_ORG_ID")

GetMachine_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetMachine_No")
   err.Raise gErrhandler.LastErrNo, "GetMachine_No", gErrhandler.LastErrMsg
End Function

