VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS866 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8130
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8130
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   0
      TabIndex        =   21
      Top             =   6630
      Width           =   11505
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   14
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "อนุมัติ"
         Height          =   375
         Left            =   210
         TabIndex        =   9
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8670
         TabIndex        =   13
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   22
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "รออนุมัติ"
         Height          =   375
         Left            =   1740
         TabIndex        =   10
         Top             =   30
         Width           =   1470
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "ยืนยันปรับปรุงทะเบียน"
         Height          =   375
         Left            =   3270
         TabIndex        =   11
         Top             =   30
         Width           =   2000
      End
      Begin VB.CommandButton CmdCancelConfirm 
         Caption         =   "ยกเลิกปรับปรุงทะเบียน"
         Height          =   375
         Left            =   5400
         TabIndex        =   12
         Top             =   30
         Width           =   2000
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   15
      TabIndex        =   15
      Top             =   0
      Width           =   11505
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   675
         Left            =   90
         TabIndex        =   20
         Top             =   135
         Width           =   11310
         Begin VB.Frame fraSearch 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame4"
            Height          =   345
            Left            =   345
            TabIndex        =   23
            Top             =   210
            Width           =   9330
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   315
               Index           =   0
               Left            =   8160
               TabIndex        =   2
               TabStop         =   0   'False
               Top             =   0
               Width           =   375
            End
            Begin EMS.SmartTextBox txtYear 
               Height          =   315
               Left            =   2595
               TabIndex        =   0
               Top             =   0
               Width           =   735
               _ExtentX        =   1296
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   4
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
            Begin EMS.SmartTextBox txtDocNo 
               Height          =   315
               Left            =   6270
               TabIndex        =   1
               Top             =   0
               Width           =   1860
               _ExtentX        =   3281
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   40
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
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"
               ForeColor       =   &H00C00000&
               Height          =   195
               Index           =   4
               Left            =   3660
               TabIndex        =   25
               Top             =   30
               Width           =   2580
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackStyle       =   0  'Transparent
               Caption         =   "ประจำปีงบประมาณ  "
               ForeColor       =   &H00C00000&
               Height          =   195
               Index           =   5
               Left            =   1170
               TabIndex        =   24
               Top             =   45
               Width           =   1395
            End
         End
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   9855
            TabIndex        =   3
            Top             =   180
            Width           =   1335
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5730
         Left            =   90
         TabIndex        =   16
         Top             =   810
         Width           =   11310
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   10785
            Picture         =   "frmEMSS866.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   120
            Width           =   375
         End
         Begin VB.CheckBox ChkSelect 
            Height          =   225
            Left            =   180
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   450
            Width           =   225
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   4845
            Left            =   135
            TabIndex        =   8
            Top             =   705
            Width           =   11025
            _ExtentX        =   19447
            _ExtentY        =   8546
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS866.frx":0700
            FormatStyle(2)  =   "frmEMSS866.frx":085C
            FormatStyle(3)  =   "frmEMSS866.frx":090C
            FormatStyle(4)  =   "frmEMSS866.frx":09C0
            FormatStyle(5)  =   "frmEMSS866.frx":0A98
            FormatStyle(6)  =   "frmEMSS866.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSS866.frx":0C30
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   9630
            TabIndex        =   5
            Top             =   120
            Width           =   1125
            _ExtentX        =   1984
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboApporve 
            Height          =   315
            Left            =   6195
            TabIndex        =   4
            Top             =   120
            Width           =   2445
            _ExtentX        =   4313
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้อนุมัติ"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   5610
            TabIndex        =   26
            Top             =   150
            Width           =   525
         End
         Begin VB.Label lblStatus 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   330
            Left            =   1620
            TabIndex        =   17
            Top             =   390
            Width           =   3480
         End
         Begin VB.Label lblSelect 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลือกทั้งหมด"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   195
            Index           =   1
            Left            =   420
            TabIndex        =   18
            Top             =   450
            Width           =   855
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   8820
            TabIndex        =   19
            Top             =   150
            Width           =   780
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   5655
            Left            =   0
            Top             =   30
            Width           =   11295
         End
      End
   End
End
Attribute VB_Name = "frmEMSS866"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS866"
Private Const SCREEN_ID = "EMSS866"
Private Const TITLE_NAME = "บันทึกอนุมัติ"

Private Enum enumTypeEditType
   EditNone = 1
   EditCheck = 2
End Enum

Private Enum sTypeCommand
   command_Select = 2  'แสดงข้อมูล
   command_Clear = 3   'เปลี่ยนเงื่อนไข
End Enum

Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private Type Reason
    REASON_DISPOSAL_ID As String
    REASON_DISPOSAL_NAME As String
End Type
Private mScreenMode As TypeMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mArReason() As Reason  'เหตุผลควรจำหน่าย
Private mArReasonNot() As Reason ' เหตุผลควรระงับ

Private Const CONST_COL_COUNT = 24
Private Const CONST_SELECT = 0
Private Const CONST_FLAG_APPROVE_NAME = 1
Private Const CONST_ORG_CODE_SCODE = 2 ' รหัสหน่วยงาน
Private Const CONST_DOH_NO = 3   'รหัสเครื่องจักร
Private Const CONST_DOH_NAME = 4   'รายละเอียดเครื่องจักร
Private Const CONST_DOH_MAKE_MODEL = 5 'รุ่น/ยี่ห้อ
Private Const CONST_CHASSIS_NUM = 6 'หมายเลขคัชซีส์
Private Const CONST_APP_OFFICE_NAME = 7 'ผู้อนุมัติ
Private Const CONST_APP_OFFICE_REMARK = 8 'เหตุผลที่อนุมัติ
Private Const CONST_APP_CREATE_USER = 9 'ผู้บันทึกอนุมัติ
Private Const CONST_APP_CREATE_DATETIME = 10 'วันที่บันทึกอนุมัติ
Private Const CONST_REASON_DISPOSAL_ID = 11 'วันที่บันทึกอนุมัติ
Private Const CONST_JN2_ID = 12 'ID ของ JN2
Private Const CONST_DOH_ID = 13 'ID ของเครื่องจักร
Private Const CONST_APPROVE_ID = 14 'ID ของการพิจารณาอนุมัติ
Private Const CONST_FLAG_APPROVE = 15
Private Const CONST_APPROVE_DATE = 16 'วันที่อนุมัติ
Private Const CONST_ORG_NAME = 17 'ชื่อหน่วยงาน
Private Const CONST_ESTIMATE_VALUE = 18
Private Const CONST_STATUS = 19
Private Const CONST_ECO_LIFE_DOH = 20
Private Const CONST_LIFE_DOH = 21
Private Const CONST_EXCEED = 22
Private Const CONST_REPL_DOH_NO = 23

Private Const CONST_STATUS_OPEN = "O"
Private Const CONST_STATUS_CLOSE = "C"
Private Const CONST_STATUS_APPROVE = "A"
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private Const CONST_1 = "1"
Private Const CONST_2 = "2"
Private Const CONST_3 = "3"
Private mCheckSelect As String
Private mOBJECT_CODE As String
Private mSearchPermission As Boolean

Public Property Let gOBJECT_CODE(pData As String)
      mOBJECT_CODE = pData
End Property

Private Sub ChkSelect_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If ChkSelect.value Then
      Call ListCheckBox(-1)
      Call LoadArrayInCombo(True)
   Else
      Call ListCheckBox(0)
      Call LoadArrayInCombo(False)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ChkSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ListCheckBox(ByVal mCase As Integer)
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      mCArray.data(i, CONST_SELECT) = mCase
      If mCase <> 0 Then
        mCArray.data(i, CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_Y
      Else
        mCArray.data(i, CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
      End If
   Next
  mCGridEx.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ListCheckBox")
   Err.Raise gErrhandler.LastErrNo, "ListCheckBox", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   Change_Check_Box (EditCheck)
   Call LoadArrayInCombo(False)
   Call SetDefaultGrid
   mCGridEx.Rebind
   grdEX.Refresh
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Change_Check_Box(ByVal enumEdit As enumTypeEditType)
   On Error GoTo ErrHandle
   If enumEdit = EditNone Then
      grdEX.Columns(CONST_SELECT + 1).EditType = jgexEditNone
      mCGridEx.Prompt_Clear
   ElseIf enumEdit = EditCheck Then
      grdEX.Columns(CONST_SELECT + 1).EditType = jgexEditCheckBox
      grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).EditType = jgexEditDropDown
      mCGridEx.Prompt_Clear
      mCGridEx.Prompt_Add (CONST_SELECT + 1)
      mCGridEx.Prompt_Add (CONST_APP_OFFICE_REMARK + 1)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_Check_Box")
   Err.Raise gErrhandler.LastErrNo, "Change_Check_Box", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCalen_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(MskDate)
   If MskDate.Text <> gConstMskDate Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      MskDate.SetFocus
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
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
   Dim sStatus As String
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData Then GoTo BEFORE_EXIT
   sStatus = Trim$(mCArray.data(1, CONST_STATUS))
   Call Enbled_Command(sStatus)
   Call LockScreenDisPlay(False)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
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

Private Sub CmdCancelConfirm_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sStatus As String
   If MsgBox("ต้องการยกเลิกปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not CancelApprEqBudget_ToDB Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData Then GoTo BEFORE_EXIT
   sStatus = Trim$(mCArray.data(1, CONST_STATUS))
   Call Enbled_Command(sStatus)
   Call LockScreenDisPlay(False)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdCancelConfirm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sStatus As String
   If MsgBox("ต้องการรออนุมัติใหม่ หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not CancelApprove_ToDB Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData Then GoTo BEFORE_EXIT
   sStatus = Trim$(mCArray.data(1, CONST_STATUS))
   Call Enbled_Command(sStatus)
   Call LockScreenDisPlay(False)
   MskDate.Text = gConstMskDate
   cboApporve.Text = ""
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CancelApprove_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long, lngCount As Long
   Dim in_BUDGET_YEAR As String, in_DocNo As String
   Dim in_DISPOSAL_TYPE As String, in_APPROVE_ID As String
   Dim sData As String
   Dim sThaiDetail As String
   Dim mServiceName As String
   Dim sMsg As String
   CancelApprove_ToDB = False
   sMsg = "ไม่สามารถรออนุมัติใหม่ได้"
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_DocNo = Trim$(txtDocNo.Text)
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DocNo) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   For i = 1 To mCArray.ItemCount
      in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngCount) Then GoTo BEFORE_EXIT
      lngCount = lngCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngCount)) Then GoTo BEFORE_EXIT
   mServiceName = "E8_DelApprEqBudget"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   CancelApprove_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprove_ToDB")
   Err.Raise gErrhandler.LastErrNo, "CancelApprove_ToDB", gErrhandler.LastErrMsg
End Function

Private Function CancelApprEqBudget_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long, lngCount As Long
   Dim in_BUDGET_YEAR As String, in_DocNo As String, in_APPROVE_ID As String
   Dim sData As String
   Dim sThaiDetail As String
   Dim mServiceName As String
   Dim sMsg As String
   CancelApprEqBudget_ToDB = False
   sMsg = "ไม่สามารถรออนุมัติใหม่ได้"
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_DocNo = Trim$(txtDocNo.Text)
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DocNo) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_CancelApprEqBudget"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   CancelApprEqBudget_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprove_ToDB")
   Err.Raise gErrhandler.LastErrNo, "CancelApprove_ToDB", gErrhandler.LastErrMsg
End Function

Private Function ConfApprEqBudget_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long, lngCount As Long
   Dim in_BUDGET_YEAR As String, in_DocNo As String, in_APPROVE_ID As String
   Dim sData As String
   Dim sThaiDetail As String
   Dim mServiceName As String
   Dim sMsg As String
   ConfApprEqBudget_ToDB = False
   sMsg = "ไม่สามารถรออนุมัติใหม่ได้"
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_DocNo = Trim$(txtDocNo.Text)
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DocNo) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_ConfApprEqBudget"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) <> RET_OK Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sThaiDetail, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If
   ConfApprEqBudget_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelApprove_ToDB")
   Err.Raise gErrhandler.LastErrNo, "CancelApprove_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sStatus As String
   If MsgBox("ต้องการยืนยันปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfApprEqBudget_ToDB Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData Then GoTo BEFORE_EXIT
   sStatus = Trim$(mCArray.data(1, CONST_STATUS))
   Call Enbled_Command(sStatus)
   Call LockScreenDisPlay(False)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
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

Private Function ConfirmApprove_ToDB(ByVal sStatus As String, ByVal sMsg As String) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim i As Long, lngCount As Long
   Dim in_BUDGET_YEAR As String
   Dim in_DOC_NO As String
   Dim in_APPROVE_DATE As String
   Dim in_DISPOSAL_TYPE As String
   Dim in_JN2_ID As String
   Dim in_DOH_ID As String
   Dim in_PRESENT_VALUE As String
   Dim in_FLAG_OFFICER_DISPOSAL As String
   Dim in_FLAG_OFFICER_AFT As String
   Dim in_FLAG_EXCEED As String
   Dim in_REASON_DISPOSAL_ID As String
   Dim in_OFFICER_OPINION As String
   Dim in_OFFICER_NAME As String
   Dim in_OFFICER_DATE As String
   Dim in_FLAG_APPROVE As String
   Dim sData As String
   Dim sThaiDetail As String
   Dim mServiceName As String
   ConfirmApprove_ToDB = False
   sMsg = "ไม่สามารถ" & sMsg & "ได้"
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   in_DOC_NO = Trim$(txtDocNo.Text)
   in_APPROVE_DATE = DateDMY2YMD(MskDate.Text)
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   For i = 1 To mCArray.ItemCount
      in_JN2_ID = Trim$(mCArray.data(i, CONST_JN2_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN2_ID", in_JN2_ID, lngCount) Then GoTo BEFORE_EXIT
      in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngCount) Then GoTo BEFORE_EXIT
      in_PRESENT_VALUE = Trim$(mCArray.data(i, CONST_ESTIMATE_VALUE))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PRESENT_VALUE", in_PRESENT_VALUE, lngCount) Then GoTo BEFORE_EXIT
      If sStatus = APPROVE_STATUS Then  ' อนุมัติ
         If val(mCArray.data(i, CONST_SELECT)) <> 0 Then in_FLAG_APPROVE = FLAG_Y Else in_FLAG_APPROVE = FLAG_N
         If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_APPROVE", in_FLAG_APPROVE, lngCount) Then GoTo BEFORE_EXIT
      End If
      in_FLAG_OFFICER_DISPOSAL = in_FLAG_APPROVE
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_OFFICER_DISPOSAL", in_FLAG_OFFICER_DISPOSAL, lngCount) Then GoTo BEFORE_EXIT
      in_FLAG_OFFICER_AFT = in_FLAG_APPROVE
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_OFFICER_AFT", in_FLAG_OFFICER_AFT, lngCount) Then GoTo BEFORE_EXIT
      If val(Trim$(mCArray.data(i, CONST_LIFE_DOH))) > (val(Trim$(mCArray.data(i, CONST_ECO_LIFE_DOH))) * val(Trim$(mCArray.data(i, CONST_EXCEED)))) Then
         in_FLAG_EXCEED = CONST_Y
      ElseIf val(Trim$(mCArray.data(i, CONST_LIFE_DOH))) < (val(Trim$(mCArray.data(i, CONST_ECO_LIFE_DOH))) * val(Trim$(mCArray.data(i, CONST_EXCEED)))) Then
         in_FLAG_EXCEED = CONST_N
      Else
         in_FLAG_EXCEED = CONST_N
      End If
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED, lngCount) Then GoTo BEFORE_EXIT
      If (StrComp(in_FLAG_OFFICER_DISPOSAL, CONST_Y) = 0) And (StrComp(in_FLAG_EXCEED, CONST_N) = 0) Then
         in_DISPOSAL_TYPE = CONST_1
      ElseIf (StrComp(in_FLAG_OFFICER_DISPOSAL, CONST_Y) = 0) And (StrComp(in_FLAG_EXCEED, CONST_Y) = 0) Then
         in_DISPOSAL_TYPE = CONST_2
      ElseIf (StrComp(in_FLAG_OFFICER_DISPOSAL, CONST_N) = 0) Then
         in_DISPOSAL_TYPE = CONST_3
      End If
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE, lngCount) Then GoTo BEFORE_EXIT
      in_OFFICER_NAME = cboApporve.Text
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OFFICER_NAME", in_OFFICER_NAME, lngCount) Then GoTo BEFORE_EXIT
      in_OFFICER_DATE = DateDMY2YMD(MskDate.Text)
      If in_OFFICER_DATE <> gConstMskDate Then
         If Validate_Date_MaskEd(MskDate, "วันที่อนุมัติ ", True) Then
            If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OFFICER_DATE", in_OFFICER_DATE, lngCount) Then GoTo BEFORE_EXIT
         End If
      End If
      in_REASON_DISPOSAL_ID = "3"
   '   in_REASON_DISPOSAL_ID = Trim$(mCArray.Data(i, CONST_REASON_DISPOSAL_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "REASON_DISPOSAL_ID", in_REASON_DISPOSAL_ID, lngCount) Then GoTo BEFORE_EXIT
       
      in_OFFICER_OPINION = "0"
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "OFFICER_OPINION ", in_OFFICER_OPINION, lngCount) Then GoTo BEFORE_EXIT
      lngCount = lngCount + 1
   Next
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngCount)) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   mServiceName = "E8_InsApprEqBudget"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, sMsg, mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Or val(sData) = RET_INVALID_PRECONDITION Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      If Trim$(sThaiDetail) <> "" Then sMsg = sMsg & "เนื่องจาก" & vbNewLine & sThaiDetail
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_DUPLICATE_DATA Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      sMsg = sMsg & "เนื่องจากข้อมูลมีการอนุมัติแล้ว"
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   ConfirmApprove_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmApprove_ToDB")
   Err.Raise gErrhandler.LastErrNo, "ConfirmApprove_ToDB", gErrhandler.LastErrMsg
End Function

Private Sub cmdExit_Click()
   On Error GoTo ErrHandle
    Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

'Private Sub cmdReport_Click()
'   frmEMSS811.Show
'End Sub

Private Function CheckData_BeforeSave() As Boolean
   On Error GoTo ErrHandle
      Dim cls As clsValidateCboOfficer
   Set cls = New clsValidateCboOfficer
   CheckData_BeforeSave = False
   If cboApporve.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ผู้อนุมัติ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboApporve.enabled Then cboApporve.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date_MaskEd(MskDate, "วันที่อนุมัติ", True) Then
      mLock.UnlockUI
      If MskDate.enabled Then MskDate.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call cls.AddCombo(cboApporve)
   If Not cls.Validate Then
      CheckData_BeforeSave = False
      GoTo BEFORE_EXIT
   End If
   
   CheckData_BeforeSave = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sStatus As String
   If mScreenMode.Mode = Add Then
      If Not CheckData_BeforeSave Then GoTo BEFORE_EXIT
      If Not ConfirmApprove_ToDB("A", "อนุมัติ") Then GoTo BEFORE_EXIT
   End If
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData Then GoTo BEFORE_EXIT
   sStatus = Trim$(mCArray.data(1, CONST_STATUS))
   Call Enbled_Command(sStatus)
   Call LockScreenDisPlay(False)
   mLock.UnlockUI
   If grdEX.enabled Then grdEX.SetFocus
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

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   Dim sOrgCode As String, sOrgSubCode As String
   ValidateData = False
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บัญชีเครื่องจักรกลที่ควรจำหน่าย"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim sYear As String, sDOC_NO As String, sDISPOSAL_TYPE As String, sDOC_STATUS As String
   Dim mServiceName As String
   Dim blnFlagNotAll As Boolean
   Dim sTemp As String
   LoadData = False
   mCArray.Clear
   mCGridEx.DataClear
   sYear = Trim$(txtYear.Text)
   sDOC_NO = Trim$(txtDocNo.Text)
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   mServiceName = "E8_LstApprEqBudget"
   If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_SPECIAL, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      LoadData = False
      Call Enbled_Command("N")
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(CONST_COL_COUNT - 1) As String
   sDOC_STATUS = gSaSc.SASDGetValue(rcode, "DOC_STATUS")
   
   If StrComp(sDOC_STATUS, CONST_STATUS_OPEN) = 0 Then
      For i = 0 To Rowcount - 1
      
         sTemp = SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i)
         pData(CONST_DOH_NO) = Format_Machine(sTemp, True)
         
         pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, rcode, "DOH_NAME", i)
         pData(CONST_LIFE_DOH) = SASDGetValue_Array(gSaSc, rcode, "LIFE_DOH", i)
         pData(CONST_ESTIMATE_VALUE) = SASDGetValue_Array(gSaSc, rcode, "ESTIMATE_VALUE", i)
         pData(CONST_EXCEED) = SASDGetValue_Array(gSaSc, rcode, "EXCEED", i)
         pData(CONST_DOH_MAKE_MODEL) = SASDGetValue_Array(gSaSc, rcode, "DOH_MAKE_MODEL", i)
         pData(CONST_CHASSIS_NUM) = SASDGetValue_Array(gSaSc, rcode, "CHASSIS_NUM", i)
         pData(CONST_ECO_LIFE_DOH) = SASDGetValue_Array(gSaSc, rcode, "ECO_LIFE_DOH", i)
         pData(CONST_REPL_DOH_NO) = SASDGetValue_Array(gSaSc, rcode, "REPL_DOH_NO", i)
         pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
         pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
         
         pData(CONST_STATUS) = sDOC_STATUS
         pData(CONST_REASON_DISPOSAL_ID) = Trim(SASDGetValue_Array(gSaSc, rcode, "REASON_DISPOSAL_ID", i))
         If pData(CONST_REASON_DISPOSAL_ID) = "" Then
            pData(CONST_APP_OFFICE_REMARK) = mArReasonNot(0).REASON_DISPOSAL_NAME
         Else
            pData(CONST_APP_OFFICE_REMARK) = mArReasonNot(val(pData(CONST_REASON_DISPOSAL_ID))).REASON_DISPOSAL_NAME
            If pData(CONST_APP_OFFICE_REMARK) = "" Then
               pData(CONST_APP_OFFICE_REMARK) = mArReason(val(pData(CONST_REASON_DISPOSAL_ID))).REASON_DISPOSAL_NAME
            End If
         End If
         pData(CONST_FLAG_APPROVE) = SASDGetValue_Array(gSaSc, rcode, "FLAG_APPROVE", i)
         If Trim$(pData(CONST_FLAG_APPROVE)) = FLAG_Y Then
            pData(CONST_SELECT) = "-1"
            pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_Y
         Else
            pData(CONST_SELECT) = "0"
            pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
            blnFlagNotAll = True
         End If
         mCArray.Add pData
      Next
   
      If Not blnFlagNotAll Then
         ChkSelect.value = 1
      End If
   End If

   If StrComp(sDOC_STATUS, CONST_STATUS_CLOSE) = 0 Or StrComp(sDOC_STATUS, CONST_STATUS_APPROVE) = 0 Then
      For i = 0 To Rowcount - 1
         pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_ID", i)
         pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
         pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
         pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i))
         pData(CONST_DOH_NAME) = SASDGetValue_Array(gSaSc, rcode, "DOH_NAME", i)
         pData(CONST_ORG_CODE_SCODE) = SASDGetValue_Array(gSaSc, rcode, "ORG_CODE_SCODE", i)
         pData(CONST_ORG_NAME) = SASDGetValue_Array(gSaSc, rcode, "ORG_NAME", i)
         pData(CONST_DOH_MAKE_MODEL) = SASDGetValue_Array(gSaSc, rcode, "DOH_MAKE_MODEL", i)
         pData(CONST_CHASSIS_NUM) = SASDGetValue_Array(gSaSc, rcode, "CHASSIS_NUM", i)
         pData(CONST_FLAG_APPROVE) = SASDGetValue_Array(gSaSc, rcode, "FLAG_APPROVE", i)
         pData(CONST_APPROVE_DATE) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_DATE", i)
         pData(CONST_APP_CREATE_USER) = SASDGetValue_Array(gSaSc, rcode, "APP_CREATE_USER", i)
         sTemp = SASDGetValue_Array(gSaSc, rcode, "OFFICER_NAME", i)
         cboApporve.Text = sTemp
         pData(CONST_APP_CREATE_DATETIME) = SASDGetValue_Array(gSaSc, rcode, "APP_CREATE_DATETIME", i)
         pData(CONST_ORG_CODE_SCODE) = Mid$(pData(CONST_ORG_CODE_SCODE), 1, 3) & "-" & Mid$(pData(CONST_ORG_CODE_SCODE), 4, 2)
         pData(CONST_STATUS) = sDOC_STATUS
         If Trim$(pData(CONST_FLAG_APPROVE)) = FLAG_Y Then
            pData(CONST_SELECT) = "-1"
            pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_Y
         Else
            pData(CONST_SELECT) = "0"
            pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
            blnFlagNotAll = True
         End If
         pData(CONST_APPROVE_DATE) = ThaiDate(pData(CONST_APPROVE_DATE), True)
         If pData(CONST_APPROVE_DATE) <> "" Then
            MskDate.Text = pData(CONST_APPROVE_DATE)
         End If
         pData(CONST_APP_CREATE_DATETIME) = ThaiDate(pData(CONST_APP_CREATE_DATETIME))
         mCArray.Add pData
      Next
   
      If Trim$(pData(CONST_APPROVE_DATE)) <> "" Then
         MskDate.Text = pData(CONST_APPROVE_DATE)
      Else
         MskDate.Text = gConstMskDate
      End If
      
      If Not blnFlagNotAll Then
         ChkSelect.value = 1
      End If
   End If
   

   
   Change_Check_Box (EditNone)
   mCGridEx.Rebind
   LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub grdEX_Change()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call CheckGrid
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdEX_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CheckGrid()
   On Error GoTo ErrHandle
   Dim i As Long
   Dim lSum As Long
   For i = 1 To grdEX.ItemCount
     If i = grdEX.RowIndex(grdEX.Row) Then
          If val(grdEX.value(CONST_SELECT + 1)) <> 0 Then
            lSum = lSum + 1
          End If
     Else
         If val(mCArray.data(i, CONST_SELECT)) <> 0 Then
            lSum = lSum + 1
         End If
     End If
   Next

   
   If lSum = grdEX.ItemCount Then
      ChkSelect.value = 1
   Else
      ChkSelect.value = 0
   End If
   
   If val(grdEX.value(CONST_SELECT + 1)) <> 0 Then
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_Y
      grdEX.value(CONST_FLAG_APPROVE_NAME + 1) = gConstFLAG_APPROVE_Y
       Call LoadArrayInCombo(True)
   Else
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
      grdEX.value(CONST_FLAG_APPROVE_NAME + 1) = gConstFLAG_APPROVE_N
       Call LoadArrayInCombo(False)
   End If
'   mCArray.Data(grdEX.RowIndex(grdEX.Row), CONST_APP_OFFICE_REMARK) = grdEX.Data(grdEX.RowIndex(grdEX.Row), CONST_APP_OFFICE_REMARK + 1)
'   mCArray.Data(grdEX.RowIndex(grdEX.Row), CONST_REASON_DISPOSAL_ID) = grdEX.Data(grdEX.RowIndex(grdEX.Row), CONST_APP_OFFICE_REMARK + 1)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckGrid", gErrhandler.LastErrMsg
End Sub

Private Sub LoadArrayInCombo(ByVal blnReasonDisposal As Boolean)
   On Error GoTo ErrHandle
   Dim i As Long
   If grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).HasValueList Then
      grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).ValueList.Clear
   End If
   If blnReasonDisposal Then
      If UBound(mArReason) > -1 Then
         grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).HasValueList = True
         For i = 0 To UBound(mArReason)
             grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).ValueList.Add val(mArReason(i).REASON_DISPOSAL_ID), mArReason(i).REASON_DISPOSAL_NAME
         Next
      End If
   Else
      If UBound(mArReasonNot) > -1 Then
         grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).HasValueList = True
         For i = 0 To UBound(mArReasonNot)
            grdEX.Columns(CONST_APP_OFFICE_REMARK + 1).ValueList.Add val(mArReasonNot(i).REASON_DISPOSAL_ID), mArReasonNot(i).REASON_DISPOSAL_NAME
         Next
      End If
   End If
   'ใส่ mCArray.Data(i, CONST_REASON_DISPOSAL_ID) = mArReason(row).REASON_DISPOSAL_ID
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadArrayInCombo")
   Err.Raise gErrhandler.LastErrNo, "LoadArrayInCombo", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSelect_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sStatus As String
   If cmdSelect.tag = command_Select Then  ' แสดงข้อมูล
      If Not ValidateData Then GoTo BEFORE_EXIT
      If Not LoadData Then
         mLock.UnlockUI
         If txtYear.enabled Then txtYear.SetFocus
         GoTo BEFORE_EXIT
      End If
      sStatus = Trim$(mCArray.data(1, CONST_STATUS))
      Call Enbled_Command(sStatus)
      Call LockScreenDisPlay(False)
      Call Change_CmdSelect(command_Clear)
      mLock.UnlockUI
      If grdEX.ItemCount > 0 Then
         If grdEX.enabled Then grdEX.SetFocus
      Else
         If fraSearch.enabled And txtYear.enabled Then txtYear.SetFocus
      End If
   Else  ' Clear ข้อมูล
      Change_Check_Box (EditNone)
      mCArray.Clear
      mCGridEx.Rebind
      MskDate.Text = gConstMskDate
      Call LockScreenDisPlay(True)
      ChkSelect.value = 0
      Call Enbled_Command("N")
      Call Change_CmdSelect(command_Select)
      mLock.UnlockUI
      txtYear.Text = ""
      txtDocNo.Text = ""
      cboApporve.Text = ""
'      cboApporve.SelectItem (-1)
      If txtYear.enabled Then txtYear.SetFocus
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LockScreenDisPlay(ByVal blnLock As Boolean)
   On Error GoTo ErrHandle
   fraSearch.enabled = blnLock
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Sub Enbled_Command(ByVal sStatus As String)
   On Error GoTo ErrHandle
   If sStatus = APPROVE_STATUS Then
      cmdAdd.enabled = False
      CmdCancelConfirm.enabled = False
      If CheckFlagOrgCenter Then
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)    'True
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)     'True
      Else
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If
      lblStatus.Caption = " ***** สถานะ อนุมัติแล้ว *****"
   ElseIf sStatus = CONFIRM_STATUS Then
      cmdAdd.enabled = False
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      CmdCancelConfirm.enabled = cBoolTag(CmdCancelConfirm.tag)    'True
      lblStatus.Caption = " ***** สถานะ ปรับปรุงทะเบียนแล้ว *****"
   ElseIf sStatus = "N" Then   'Normal   สถานะ initial
      cmdAdd.enabled = False
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      CmdCancelConfirm.enabled = False
      lblStatus.Caption = ""
   Else
      If CheckFlagOrgCenter Then
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)    'True
      Else
         cmdAdd.enabled = False
      End If
      cmdEdit.enabled = False
      cmdDelete.enabled = False
      CmdCancelConfirm.enabled = False
      lblStatus.Caption = " ***** สถานะ รออนุมัติ *****"
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Enbled_Command")
   Err.Raise gErrhandler.LastErrNo, "Enbled_Command", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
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

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   Set frmEMSS866 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
   On Error GoTo ErrHandle
   Dim sTemp As String
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   
   'Permission ?Check
   mCheckSelect = Trim$(cmdSelect.tag)
   
   cmdFind(0).enabled = cBoolTag(cmdFind(0).tag)
   cmdSelect.enabled = cBoolTag(cmdSelect.tag)

   Call bSetUI(mScreenMode.Mode)
   Call InitialGrid

   If Not LoadData_Reason Then GoTo BEFORE_EXIT
   If Not LoadData_ReasonNot Then GoTo BEFORE_EXIT
   Call Change_CmdSelect(command_Select)
   Call Enbled_Command("N")
   cboApporve.Clone = gCboOfficer
   cboApporve.LockLevel = cbsOffice
   Shape1.FillColor = COLOR_TAB_PANEL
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

Private Function ControlPermission() As Boolean
   On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdFind(0).tag = gE8_CMD_SERACH  ' ค้นหา
   cmdSelect.tag = gE8_CMD_SERACH  ' ค้นหา
   cmdAdd.tag = gE8_CMD_APPROVE   ' อนุมัติ
   cmdEdit.tag = gE8_CMD_CONFIRM  ' ปรับปรุงทะเบียน
   cmdDelete.tag = gE8_CMD_WAIT_APPROVE ' รออนุมัติ
   CmdCancelConfirm.tag = gE8_CMD_CANCEL_CONFIRM ' ยกเลิกปรับปรุงทะเบียน
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
   'mCheckSelect = Trim$(cmdSelect.tag)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub Change_CmdSelect(ByVal sType As sTypeCommand)
   On Error GoTo ErrHandle
   cmdSelect.tag = sType
   If sType = command_Select Then
      cmdSelect.Caption = "แสดงข้อมูล"
   Else
      cmdSelect.Caption = "เปลี่ยนเงื่อนไข"
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_CmdSelect")
   Err.Raise gErrhandler.LastErrNo, "Change_CmdSelect", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "เลือก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/ไม่อนุมัติ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดเครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เจ้าหน้าที่ที่อนุมัติ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditDropDown, "เหตุผลที่อนุมัติ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เหตุผลที่อนุมัติ", 0, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_APPROVE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_DATE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ESTIMATE_VALUE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "STATUS", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ECO_LIFE_DOH", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "LIFE_DOH", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EXCEED", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPL_DOH_NO", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 21
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)
   grdEX.AllowEdit = True
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
   On Error GoTo ErrHandle
   Dim UI As control
      Select Case enScrMode
         Case Enum_ScrMode.Initial
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                     UI.Locked = False
                     UI.TabStop = True
               ElseIf TypeOf UI Is Label Then
                  If UI.name = "lblSelect" Then
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is CheckBox Then
                     UI.enabled = False
                     UI.value = 0
               ElseIf TypeOf UI Is Frame Then
                  If UI.name = fraSearch.name Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = False
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.name = MskDate.name Then
                     UI.TabStop = False
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdSelect.name Or UI.name = cmdFind(0).name Then
                     If CheckFlagOrgCenter Then
                        UI.enabled = cBoolTag(mCheckSelect)   'True
                     Else
                        UI.enabled = False
                     End If
                     UI.Visible = True
                  ElseIf UI.name = cmdExit.name Or UI.name = cmdFind(0).name Then
                     UI.enabled = True
                     UI.Visible = True
                  ElseIf UI.name = cmdDelete.name Or UI.name = cmdEdit.name Or UI.name = cmdAdd.name Or UI.name = cmdCalen.name Or UI.name = CmdCancelConfirm.name Then
                     UI.enabled = False
                     UI.Visible = True
                  Else
                     UI.enabled = False
                     UI.Visible = False
                  End If
               End If
            Next
         Case Enum_ScrMode.Add
            For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                  '   UI.Locked = True
                  '   UI.TabStop = False
               ElseIf TypeOf UI Is Label Then
                  If UI.name = "lblSelect" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is CheckBox Then
                     UI.enabled = True
                     UI.value = 0
               ElseIf TypeOf UI Is Frame Then
                  If UI.name = fraSearch.name Then
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = True
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.name = MskDate.name Then
                     UI.TabStop = True
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdAdd.name Then
                     UI.enabled = False
                     UI.Visible = True
                  ElseIf UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdCalen.name Or UI.name = cmdFind(0).name Then
                     UI.enabled = True
                     UI.Visible = True
                  ElseIf UI.name = cmdSelect.name Then
                     UI.enabled = False
                     UI.Visible = True
                  Else
                     UI.enabled = False
                     UI.Visible = False
                  End If
               End If
            Next
         Case Enum_ScrMode.Edit
               For Each UI In Controls
               If TypeOf UI Is SmartTextBox Then
                     'UI.Locked = True
                     'UI.TabStop = False
               ElseIf TypeOf UI Is Label Then
                  If UI.name = "lblSelect" Then
                     UI.enabled = True
                  End If
               ElseIf TypeOf UI Is CheckBox Then
                     UI.enabled = True
               ElseIf TypeOf UI Is Frame Then
                  If UI.name = fraSearch.name Then
                     UI.enabled = False
                  End If
               ElseIf TypeOf UI Is MaskEdBox Then
                  UI.enabled = True
                  If UI.name = MskDate.name Then
                     'UI.TabStop = False
                  End If
               ElseIf TypeOf UI Is ComboSelect Then
                  UI.enabled = True
               ElseIf TypeOf UI Is CommandButton Then
                  If UI.name = cmdEdit.name Then
                     If CheckFlagOrgCenter Then
                        UI.enabled = cBoolTag(UI.tag)  'True
                     Else
                        UI.enabled = False
                     End If
                     UI.Visible = True
                  ElseIf UI.name = cmdSave.name Or UI.name = cmdCancel.name Or UI.name = cmdCalen.name Then
                     UI.enabled = True
                     UI.Visible = True
                  ElseIf UI.name = cmdSelect.name Then
                     UI.enabled = False
                     UI.Visible = True
                  Else
                     UI.enabled = False
                     UI.Visible = False
                  End If
               End If
            Next
      End Select
      Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDate)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
   On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtYear_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFind_Click(Index As Integer)
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Index = 0 Then
         Call ShowPopUpDocNo
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpDocNo()
   On Error GoTo ErrHandle
   Dim sDOC_NO As String
   Dim sYear As String
   Dim sStatus As String
   Dim ErrCode As Long
   Dim FrmPopUp As frmEMSS820
   Set FrmPopUp = New frmEMSS820
   FrmPopUp.gCase = gConstCaseJN1
   FrmPopUp.gService_Type = "JN1"
   Load FrmPopUp
   FrmPopUp.show vbModal
   If FrmPopUp.gConfirm Then
      sDOC_NO = FrmPopUp.gDocNo1
      sYear = FrmPopUp.gYear
      Unload FrmPopUp
      txtDocNo.Text = sDOC_NO
      txtYear.Text = sYear
      Me.MousePointer = 11
      Screen.MousePointer = 11
      If Not LoadData() Then GoTo BEFORE_EXIT
      
      mLock.UnlockUI
      sStatus = Trim$(mCArray.data(1, CONST_STATUS))
      Call Enbled_Command(sStatus)
      Call LockScreenDisPlay(False)
      Call Change_CmdSelect(command_Clear)
      mLock.UnlockUI
      If grdEX.ItemCount > 0 Then
         If grdEX.enabled Then grdEX.SetFocus
      Else
         If fraSearch.enabled And txtYear.enabled Then txtYear.SetFocus
      End If
   Else
      Unload FrmPopUp
   End If
BEFORE_EXIT:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Exit Sub
ErrHandle:
   Me.MousePointer = 0
   Screen.MousePointer = 0
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Function LoadData_Reason() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim mServiceName As String, sName As String
   Dim pData() As String
   Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
   Dim i As Long
   LoadData_Reason = False
   blnFlag = False
   sName = "เหตุผลการพิจารณา"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "Y") Then GoTo BEFORE_EXIT
   mServiceName = "E8_LstReasonDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   
   If rcode <= 0 Then
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(2) As String
   ReDim mArReason(0) As Reason
   For i = 0 To Rowcount - 1
      pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      If Trim$(pData(2)) = "Y" Then
         If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
            ReDim Preserve mArReason(UBound(mArReason) + 1) As Reason
         End If
         pData(0) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_ID" & "[" & i & "]")
         pData(1) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_NAME" & "[" & i & "]")
         mArReason(UBound(mArReason)).REASON_DISPOSAL_ID = pData(0)
         mArReason(UBound(mArReason)).REASON_DISPOSAL_NAME = pData(1)
         'cboReason.AddItem mArReason(UBound(mArReason)).REASON_DISPOSAL_NAME, UBound(mArReason)
         blnFlag = True
      End If
   Next
   If Not blnFlag Then
      Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   LoadData_Reason = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_Reason")
   Err.Raise gErrhandler.LastErrNo, "LoadData_Reason", gErrhandler.LastErrMsg
End Function

Private Function LoadData_ReasonNot() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim mServiceName As String, sName As String
   Dim pData() As String
   Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
   Dim i As Long
   LoadData_ReasonNot = False
   blnFlag = False
   sName = "เหตุผลการพิจารณา"
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_DISPOSAL", "N") Then GoTo BEFORE_EXIT
   mServiceName = "E8_LstReasonDisposal"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      Call GetResMsg(0, GetMsg(No_Data_Found, sName), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If
   sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
   Rowcount = val(sData)
   ReDim pData(2) As String
   ReDim mArReasonNot(0) As Reason
   For i = 0 To Rowcount - 1
      pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      If Trim$(pData(2)) = "Y" Then
         If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
            ReDim Preserve mArReasonNot(UBound(mArReasonNot) + 1) As Reason
         End If
         pData(0) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_ID" & "[" & i & "]")
         pData(1) = gSaSc.SASDGetValue(rcode, "REASON_DISPOSAL_NAME" & "[" & i & "]")
         mArReasonNot(UBound(mArReasonNot)).REASON_DISPOSAL_ID = pData(0)
         mArReasonNot(UBound(mArReasonNot)).REASON_DISPOSAL_NAME = pData(1)
         'cboReason.AddItem mArReasonNot(UBound(mArReasonNot)).REASON_DISPOSAL_NAME, UBound(mArReasonNot)
         blnFlag = True
      End If
   Next
   If Not blnFlag Then
      Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   LoadData_ReasonNot = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_ReasonNot")
   Err.Raise gErrhandler.LastErrNo, "LoadData_ReasonNot", gErrhandler.LastErrMsg
End Function

Private Sub SetDefaultGrid()
   On Error GoTo ErrHandle
   Dim i As Long
   For i = 1 To grdEX.ItemCount
      mCArray.data(grdEX.RowIndex(i - 1), CONST_APP_OFFICE_REMARK) = mArReasonNot(0).REASON_DISPOSAL_NAME
      mCArray.data(grdEX.RowIndex(i - 1), CONST_REASON_DISPOSAL_ID) = mArReasonNot(0).REASON_DISPOSAL_ID
   Next
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultGrid")
   Err.Raise gErrhandler.LastErrNo, "SetDefaultGrid", gErrhandler.LastErrMsg
End Sub
