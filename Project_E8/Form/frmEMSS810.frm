VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS810 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ล้าง"
   ClientHeight    =   7020
   ClientLeft      =   -30
   ClientTop       =   2310
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   90
      TabIndex        =   13
      Top             =   -45
      Width           =   11505
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5370
         Left            =   90
         TabIndex        =   19
         Top             =   1170
         Width           =   11310
         Begin VB.CheckBox ChkSelect 
            Height          =   225
            Left            =   180
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   180
            Width           =   225
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   10785
            Picture         =   "frmEMSS810.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   90
            Width           =   375
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   4755
            Left            =   135
            TabIndex        =   5
            Top             =   465
            Width           =   11025
            _ExtentX        =   19447
            _ExtentY        =   8387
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
            FormatStyle(1)  =   "frmEMSS810.frx":0700
            FormatStyle(2)  =   "frmEMSS810.frx":085C
            FormatStyle(3)  =   "frmEMSS810.frx":090C
            FormatStyle(4)  =   "frmEMSS810.frx":09C0
            FormatStyle(5)  =   "frmEMSS810.frx":0A98
            FormatStyle(6)  =   "frmEMSS810.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSS810.frx":0C30
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   285
            Left            =   9660
            TabIndex        =   4
            Top             =   105
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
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
            Left            =   3390
            TabIndex        =   23
            Top             =   120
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
            TabIndex        =   22
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   8730
            TabIndex        =   21
            Top             =   120
            Width           =   900
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   5325
            Left            =   0
            Top             =   0
            Width           =   11295
         End
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1005
         Left            =   90
         TabIndex        =   14
         Top             =   135
         Width           =   11310
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   8565
            TabIndex        =   3
            Top             =   345
            Width           =   1335
         End
         Begin VB.Frame fraSearch 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame4"
            Height          =   690
            Left            =   1875
            TabIndex        =   15
            Top             =   180
            Width           =   6030
            Begin VB.ComboBox cboType 
               Height          =   315
               ItemData        =   "frmEMSS810.frx":0E08
               Left            =   2295
               List            =   "frmEMSS810.frx":0E15
               Style           =   2  'Dropdown List
               TabIndex        =   2
               Top             =   360
               Width           =   3660
            End
            Begin EMS.SmartTextBox txtYear 
               Height          =   315
               Left            =   2295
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
            Begin EMS.SmartTextBox txtSequnce 
               Height          =   315
               Left            =   5220
               TabIndex        =   1
               Top             =   0
               Width           =   690
               _ExtentX        =   1217
               _ExtentY        =   556
               Alignment       =   2
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               InputStyle      =   1
               MaxValue        =   0
               MaxLength       =   2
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
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประเภทการอนุมัติเครื่องจักรกล "
               ForeColor       =   &H00C00000&
               Height          =   330
               Index           =   3
               Left            =   -135
               TabIndex        =   18
               Top             =   405
               Width           =   2400
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ครั้งที่ "
               ForeColor       =   &H00C00000&
               Height          =   330
               Index           =   4
               Left            =   3645
               TabIndex        =   17
               Top             =   45
               Width           =   1545
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackStyle       =   0  'Transparent
               Caption         =   "ประจำปีงบประมาณ  "
               ForeColor       =   &H00C00000&
               Height          =   330
               Index           =   5
               Left            =   765
               TabIndex        =   16
               Top             =   45
               Width           =   1500
            End
         End
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   75
      TabIndex        =   12
      Top             =   6585
      Width           =   11505
      Begin VB.CommandButton CmdCancelConfirm 
         Caption         =   "ยกเลิกปรับปรุงทะเบียน"
         Height          =   375
         Left            =   5400
         TabIndex        =   25
         Top             =   30
         Width           =   2000
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "ยืนยันปรับปรุงทะเบียน"
         Height          =   375
         Left            =   3270
         TabIndex        =   8
         Top             =   30
         Width           =   2000
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "รออนุมัติ"
         Height          =   375
         Left            =   1740
         TabIndex        =   7
         Top             =   30
         Width           =   1470
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   10
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8670
         TabIndex        =   9
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "อนุมัติ"
         Height          =   375
         Left            =   210
         TabIndex        =   6
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   11
         Top             =   45
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSS810"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS810"
Private Const SCREEN_ID = "EMSS810"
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

Private mScreenMode As TypeMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Const CONST_COL_COUNT = 16
Private Const CONST_SELECT = 0
Private Const CONST_FLAG_APPROVE_NAME = 1
Private Const CONST_ORG_CODE_SCODE = 2 ' รหัสหน่วยงาน
Private Const CONST_DOH_NO = 3   'รหัสเครื่องจักร
Private Const CONST_DOH_MAKE_MODEL = 4 'รุ่น/ยี่ห้อ
Private Const CONST_CHASSIS_NUM = 5 'หมายเลขคัชซีส์
Private Const CONST_APP_CREATE_USER = 6 'ผู้บันทึกอนุมัติ
Private Const CONST_APP_CREATE_DATETIME = 7 'วันที่บันทึกอนุมัติ
Private Const CONST_JN2_ID = 8 'ID ของ JN2
Private Const CONST_DOH_ID = 9 'ID ของเครื่องจักร
Private Const CONST_APPROVE_ID = 10 'ID ของการพิจารณาอนุมัติ
Private Const CONST_FLAG_APPROVE = 11
Private Const CONST_APPROVE_DATE = 12 'วันที่อนุมัติ
Private Const CONST_ORG_NAME = 13 'ชื่อหน่วยงาน
Private Const CONST_STATUS = 14
Private Const CONST_JN2_DATE = 15
Private mCheckSelect As String
Private mDocdate As String
Private mOBJECT_CODE As String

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
Else
   Call ListCheckBox(0)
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
   mCGridEx.Rebind
   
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
      mCGridEx.Prompt_Clear
      mCGridEx.Prompt_Add (CONST_SELECT + 1)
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

Call ClickCalendar(mskDate)
If mskDate.Text <> gConstMskDate Then
   If Not mLock Is Nothing Then mLock.UnlockUI
   mskDate.SetFocus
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
   If Not ConfirmApprove_ToDB("R", "ยกเลิกปรับปรุงทะเบียน") Then GoTo BEFORE_EXIT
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
Dim in_BUDGET_YEAR As String, in_TIMES_NO As String
Dim in_DISPOSAL_TYPE As String, in_APPROVE_ID As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String
Dim sMsg As String

CancelApprove_ToDB = False
sMsg = "ไม่สามารถรออนุมัติใหม่ได้"
in_BUDGET_YEAR = Trim$(txtYear.Text)
in_TIMES_NO = Trim$(txtSequnce.Text)
in_DISPOSAL_TYPE = GetDisPosal_Type

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If

For i = 1 To mCArray.ItemCount

   in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngCount) Then GoTo BEFORE_EXIT
   lngCount = lngCount + 1
   
Next
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngCount)) Then GoTo BEFORE_EXIT

mServiceName = "E8_CancelEquipApprove"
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim sStatus As String

'   If Not GetDefineTimes Then
'      GoTo BEFORE_EXIT
'   End If

If MsgBox("ต้องการยืนยันปรับปรุงทะเบียน หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not ConfirmApprove_ToDB("C", "ปรับปรุงทะเบียน") Then GoTo BEFORE_EXIT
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
Dim in_BUDGET_YEAR As String, in_TIMES_NO As String
Dim in_DISPOSAL_TYPE As String, in_APPROVE_ID As String
Dim in_APPROVE_DATE As String, in_FLAG_APPROVE As String
Dim in_DOH_ID As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String
Dim sAppDate As String
Dim sJN2Date As String
ConfirmApprove_ToDB = False
sMsg = "ไม่สามารถ" & sMsg & "ได้"

in_BUDGET_YEAR = Trim$(txtYear.Text)
in_TIMES_NO = Trim$(txtSequnce.Text)
in_DISPOSAL_TYPE = GetDisPosal_Type
in_APPROVE_DATE = DateDMY2YMD(mskDate.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", in_DISPOSAL_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "APPROVE_DATE", in_APPROVE_DATE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน   'SpLerk Modify ส่ง เฉพาะ นอกเงินทุน  Splerk Mod ส่ง มาทุกครั้ง check ที่ Service
 If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'End If

For i = 1 To mCArray.ItemCount
   mDocdate = Trim$(mCArray.data(i, CONST_JN2_DATE))
   sAppDate = mskDate.Text
   sJN2Date = mDocdate
   If sJN2Date <> "" Then
      mDocdate = ThaiDate(mDocdate)
      sJN2Date = ThaiDate(sJN2Date)
      sJN2Date = DateDMY2YMD(sJN2Date)
      sJN2Date = Replace(sJN2Date, "-", "")
      
      sAppDate = DateDMY2YMD(sAppDate)
      sAppDate = Replace(sAppDate, "-", "")
   End If
   If val(sJN2Date) > val(sAppDate) Then
      Call GetResMsg(0, "วันที่อนุมัติ ต้องไม่น้อยกว่าวันที่ทำ จน.2 (" & mDocdate & ") ของหมายเลขเครื่องจักรกล " & vbCrLf & Trim$(mCArray.data(i, CONST_DOH_NO)), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate.enabled Then mskDate.SetFocus
      GoTo BEFORE_EXIT
   End If

   in_APPROVE_ID = Trim$(mCArray.data(i, CONST_APPROVE_ID))
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "APPROVE_ID", in_APPROVE_ID, lngCount) Then GoTo BEFORE_EXIT
   
   If sStatus = APPROVE_STATUS Then  ' อนุมัติ
      If val(mCArray.data(i, CONST_SELECT)) <> 0 Then in_FLAG_APPROVE = FLAG_Y Else in_FLAG_APPROVE = FLAG_N
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_APPROVE", in_FLAG_APPROVE, lngCount) Then GoTo BEFORE_EXIT
   Else
      in_DOH_ID = Trim$(mCArray.data(i, CONST_DOH_ID))
      If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "DOH_ID", in_DOH_ID, lngCount) Then GoTo BEFORE_EXIT
   End If
   
   lngCount = lngCount + 1
   
Next

If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngCount)) Then GoTo BEFORE_EXIT

mServiceName = "E8_ConfEquipApprove"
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

'Private Function GetDefineTimes() As Boolean
'On Error GoTo ErrHandle
'Dim pSASD As Long
'Dim rcode As Long
'Dim sData As String
'Dim pData(2) As String
'Dim sYear As String, sTime_No As String
'Dim sMsgThai As String
'Dim mServiceName As String
'GetDefineTimes = False
'
'
'sYear = Trim$(txtYear.Text)
'sTime_No = Trim$(txtSequnce.Text)
'
'pSASD = gSASc.SASDAlloc
'If Not modutil.SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
'If Not modutil.SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
'If Not modutil.SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
'If Not modutil.SASDAddVar(gSASc, pSASD, "TIMES_NO", sTime_No) Then GoTo BEFORE_EXIT
'
'If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
'   If Not modutil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'End If
'
''If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'
'mServiceName = "E8_GetDefineTimes"
'rcode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT)
'
'If rcode <= 0 Then
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'   Call EndProgram
'   GoTo BEFORE_EXIT
'End If
'
'sData = gSASc.SASDGetValue(rcode, "RET_CODE")
'If val(sData) = RET_DATA_NOT_FOUND Then
'   sMsgThai = "ครั้งที่พิจารณาเสนอ" & vbNewLine & "กรุณากำหนดครั้งที่พิจารณาเสนอก่อน"
'   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
'   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'   GoTo BEFORE_EXIT
'End If
'
'pData(0) = SASDGetValue(gSASc, rcode, "FLAG_CANNOT_EDIT")
'
'If Trim$(pData(0)) = FLAG_Y Then
'   sMsgThai = "ไม่สามารแก้ไขผลการอนุมัติได้" & vbNewLine '& "กรุณากลับไปกำหนดที่ครั้งที่พิจารณาเสนอ"
'   Call GetResMsg(0, sMsgThai, , vbInformation, MSG_TITLE_INFORMATION)
'   GoTo BEFORE_EXIT
'End If
'
'GetDefineTimes = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, rcode)
'   Call gErrhandler.LogError(MODULE_NAME, "GetDefineTimes")
'   Err.Raise gErrhandler.LastErrNo, "GetDefineTimes", gErrhandler.LastErrMsg
'End Function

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
Dim sAppDate As String
Dim sJN5Date As String
CheckData_BeforeSave = False
If Not Validate_Date(mskDate.Text, True, , "วันที่อนุมัติ", , True) Then
   mLock.UnlockUI
   If mskDate.enabled Then mskDate.SetFocus
   GoTo BEFORE_EXIT
ElseIf Not Validate_Date_InBudgetYear(mskDate, txtYear.Text) Then
   mLock.UnlockUI
   If mskDate.enabled Then mskDate.SetFocus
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

'If Trim$(txtYear.Text) = "" Then
'   Call GetResMsg(0, GetMsg(Missing_Data, "ประจำปีงบประมาณ [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'   mLock.UnlockUI
'   txtYear.SetFocus
'   GoTo BEFORE_EXIT
'Else
'   If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Or val(txtYear.Text) < 2500 Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      txtYear.SetFocus
'      GoTo BEFORE_EXIT
'   End If
'End If
If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
End If

If Trim$(txtSequnce.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "ครั้งที่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtSequnce.SetFocus
   GoTo BEFORE_EXIT
Else

   If Not CheckNumberFloating(txtSequnce.Text, "99") Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ครั้งที่", " [ตัวเลขไม่เกิน 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtSequnce.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If cboType.listindex = -1 Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประเภทการอนุมัติเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If cboType.enabled Then cboType.SetFocus
   GoTo BEFORE_EXIT
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function GetDisPosal_Type() As String
On Error GoTo ErrHandle
If cboType.Text = DISPOSAL_TYPE_NO_EXCEED_NAME Then
   GetDisPosal_Type = DISPOSAL_TYPE_NO_EXCEED
ElseIf cboType.Text = DISPOSAL_TYPE_EXCEED_NAME Then
   GetDisPosal_Type = DISPOSAL_TYPE_EXCEED
ElseIf cboType.Text = DISPOSAL_TYPE_HOLD_NAME Then
   GetDisPosal_Type = DISPOSAL_TYPE_HOLD
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDisPosal_Type")
   Err.Raise gErrhandler.LastErrNo, "GetDisPosal_Type", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sYear As String, sTIMES_NO As String, sDISPOSAL_TYPE As String
Dim mServiceName As String
Dim blnFlagNotAll As Boolean

LoadData = False
mCArray.Clear
mCGridEx.DataClear

sYear = Trim$(txtYear.Text)
sTIMES_NO = Trim$(txtSequnce.Text)
sDISPOSAL_TYPE = GetDisPosal_Type

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_TYPE", sDISPOSAL_TYPE) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", sTIMES_NO) Then GoTo BEFORE_EXIT

If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then   ' ส่ง เฉพาะ นอกเงินทุน
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_LstEquipApprove"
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
mDocdate = SASDGetValue(gSaSc, rcode, "DOC_DATE")

For i = 0 To Rowcount - 1
   pData(CONST_DOH_NO) = Format_Machine(SASDGetValue_Array(gSaSc, rcode, "DOH_NO", i), True)
   pData(CONST_FLAG_APPROVE) = SASDGetValue_Array(gSaSc, rcode, "FLAG_APPROVE", i)
   pData(CONST_ORG_CODE_SCODE) = SASDGetValue_Array(gSaSc, rcode, "ORG_CODE_SCODE", i)
   pData(CONST_DOH_MAKE_MODEL) = SASDGetValue_Array(gSaSc, rcode, "DOH_MAKE_MODEL", i)
   pData(CONST_CHASSIS_NUM) = SASDGetValue_Array(gSaSc, rcode, "CHASSIS_NUM", i)
   pData(CONST_APP_CREATE_USER) = SASDGetValue_Array(gSaSc, rcode, "APP_CREATE_USER", i)
   pData(CONST_APP_CREATE_DATETIME) = SASDGetValue_Array(gSaSc, rcode, "APP_CREATE_DATETIME", i)
   pData(CONST_DOH_ID) = SASDGetValue_Array(gSaSc, rcode, "DOH_ID", i)
   pData(CONST_JN2_ID) = SASDGetValue_Array(gSaSc, rcode, "JN2_ID", i)
   pData(CONST_APPROVE_ID) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_ID", i)
   pData(CONST_APPROVE_DATE) = SASDGetValue_Array(gSaSc, rcode, "APPROVE_DATE", i)
   pData(CONST_ORG_NAME) = SASDGetValue_Array(gSaSc, rcode, "ORG_NAME", i)
   pData(CONST_STATUS) = SASDGetValue_Array(gSaSc, rcode, "STATUS", i)
   pData(CONST_JN2_DATE) = SASDGetValue_Array(gSaSc, rcode, "JN2_DATE", i)
   pData(CONST_ORG_CODE_SCODE) = Mid$(pData(CONST_ORG_CODE_SCODE), 1, 3) & "-" & Mid$(pData(CONST_ORG_CODE_SCODE), 4, 2)
   
   If Trim$(pData(CONST_FLAG_APPROVE)) = FLAG_Y Then
      pData(CONST_SELECT) = "-1"
      pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_Y
   Else
      pData(CONST_SELECT) = "0"
      pData(CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
      blnFlagNotAll = True
   End If

   pData(CONST_APPROVE_DATE) = ThaiDate(pData(CONST_APPROVE_DATE), True)
   pData(CONST_APP_CREATE_DATETIME) = ThaiDate(pData(CONST_APP_CREATE_DATETIME))
   
   mCArray.Add pData
  
Next

If Trim$(pData(CONST_APPROVE_DATE)) <> "" Then
   mskDate.Text = pData(CONST_APPROVE_DATE)
Else
   mskDate.Text = gConstMskDate
End If

If Not blnFlagNotAll Then
   ChkSelect.value = 1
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
   Else
      mCArray.data(grdEX.RowIndex(grdEX.Row), CONST_FLAG_APPROVE_NAME) = gConstFLAG_APPROVE_N
      grdEX.value(CONST_FLAG_APPROVE_NAME + 1) = gConstFLAG_APPROVE_N
   End If
   
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckGrid", gErrhandler.LastErrMsg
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
   txtYear.Text = ""
   txtSequnce.Text = ""
   cboType.listindex = -1
   mskDate.Text = gConstMskDate
   Call LockScreenDisPlay(True)
   ChkSelect.value = 0
   Call Enbled_Command("N")
   Call Change_CmdSelect(command_Select)
   mLock.UnlockUI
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
cboType.enabled = blnLock


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Sub Enbled_Command(ByVal sStatus As String)
On Error GoTo ErrHandle

'IF :STATUS = 'A' THEN /*ผ่าน การอนุมัติไปแล้ว */
'-  ให้  ปุ่ม อนุมัติ  Enabled = False
'            ปุ่ม รออนุมัติ  Enabled = True
'            ปุ่ม ปรับปรุงทะเบียน  Enabled = True
'   ELSE IF :STATUS = 'C' THEN /*Confirm ปรับปรุงทะเบียนแล้ว ไม่สามารถอนุมัติ,รออนุมัติได้*/
'      -  มี Lable บอกว่า "ไม่สามารถปรับปรุงข้อมูลได้" เนื่องจาก "ปรับปรุงทะเบียนแล้ว"
'-     ให้  ปุ่ม อนุมัติ  Enabled = False
'            ปุ่ม รออนุมัติ  Enabled = False
'            ปุ่ม ปรับปรุงทะเบียน  Enabled = False
'   ELSE IF Trim(:STATUS) = ""  THEN /* ยังไม่อนุมัติ*/
'-     ให้  ปุ่ม อนุมัติ  Enabled = True
'            ปุ่ม รออนุมัติ  Enabled = False
'            ปุ่ม ปรับปรุงทะเบียน  Enabled = False
'End If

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
   Set frmEMSS810 = Nothing
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
   mCheckSelect = Trim$(cmdSelect.tag)
   
   Call bSetUI(mScreenMode.Mode)
   Call InitialGrid
   Call InitCombo
   Call Change_CmdSelect(command_Select)
   Call Enbled_Command("N")
   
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
    cmdSelect.tag = gE8_CMD_SERACH  ' ค้นหา
    cmdAdd.tag = gE8_CMD_APPROVE   ' อนุมัติ
    cmdEdit.tag = gE8_CMD_CONFIRM  ' ปรับปรุงทะเบียน
    cmdDelete.tag = gE8_CMD_WAIT_APPROVE ' รออนุมัติ
    CmdCancelConfirm.tag = gE8_CMD_CANCEL_CONFIRM ' ยกเลิกปรับปรุงทะเบียน
'    Call SetTagPermission(Me, mOBJECT_CODE, True)
    
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub InitCombo()
On Error GoTo ErrHandle

cboType.Clear
cboType.AddItem DISPOSAL_TYPE_NO_EXCEED_NAME
cboType.AddItem DISPOSAL_TYPE_EXCEED_NAME
cboType.AddItem DISPOSAL_TYPE_HOLD_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCombo", gErrhandler.LastErrMsg
End Sub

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
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/ไม่อนุมัติ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_ID", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_APPROVE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "APPROVE_DATE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_NAME", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN2_DATE", 0, jgexAlignCenter, , , False)

m_TotalWidth = 16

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
               If UI.Name = "lblSelect" Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = False
                  UI.value = 0
            ElseIf TypeOf UI Is Frame Then
               If UI.Name = fraSearch.Name Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.Name = mskDate.Name Then
                  UI.TabStop = False
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSelect.Name Then
                  If CheckFlagOrgCenter Then
                     UI.enabled = cBoolTag(mCheckSelect)   'True
                  Else
                     UI.enabled = False
                  End If
                  UI.Visible = True
               ElseIf UI.Name = cmdExit.Name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.Name = cmdDelete.Name Or UI.Name = cmdEdit.Name Or UI.Name = cmdAdd.Name Or UI.Name = cmdCalen.Name Or UI.Name = CmdCancelConfirm.Name Then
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
               If UI.Name = "lblSelect" Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
                  UI.value = 0
            ElseIf TypeOf UI Is Frame Then
               If UI.Name = fraSearch.Name Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.Name = mskDate.Name Then
                  UI.TabStop = True
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdAdd.Name Then
                  UI.enabled = False
                  UI.Visible = True
               ElseIf UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = cmdCalen.Name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.Name = cmdSelect.Name Then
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
               If UI.Name = "lblSelect" Then
                  UI.enabled = True
               End If
            ElseIf TypeOf UI Is CheckBox Then
                  UI.enabled = True
            ElseIf TypeOf UI Is Frame Then
               If UI.Name = fraSearch.Name Then
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is MaskEdBox Then
               UI.enabled = True
               If UI.Name = mskDate.Name Then
                  'UI.TabStop = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdEdit.Name Then
                  If CheckFlagOrgCenter Then
                     UI.enabled = cBoolTag(UI.tag)  'True
                  Else
                     UI.enabled = False
                  End If
                  UI.Visible = True
               ElseIf UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = cmdCalen.Name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.Name = cmdSelect.Name Then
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


Call SetHighLightMaskEdBox(mskDate)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSequnce_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtSequnce)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSequnce_GotFocus")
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
