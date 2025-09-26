VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS824 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ล้าง"
   ClientHeight    =   7020
   ClientLeft      =   -210
   ClientTop       =   1350
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   45
      TabIndex        =   11
      Top             =   6585
      Width           =   11445
      Begin VB.CommandButton cmdDelete 
         Caption         =   "รออนุมัติ"
         Height          =   375
         Left            =   1560
         TabIndex        =   5
         Top             =   45
         Width           =   1470
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8640
         TabIndex        =   6
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   7
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "บันทึกอนุมัติ"
         Height          =   375
         Left            =   135
         TabIndex        =   4
         Top             =   45
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   8
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   45
      TabIndex        =   9
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   915
         Left            =   135
         TabIndex        =   12
         Top             =   135
         Width           =   11265
         Begin VB.Frame fraSearch 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Caption         =   "Frame4"
            Height          =   375
            Left            =   2790
            TabIndex        =   15
            Top             =   315
            Width           =   4080
            Begin VB.CommandButton cmdFind 
               Caption         =   "..."
               Height          =   345
               Left            =   3690
               TabIndex        =   16
               TabStop         =   0   'False
               Top             =   30
               Width           =   375
            End
            Begin EMS.SmartTextBox txtDocNo 
               Height          =   315
               Left            =   1935
               TabIndex        =   0
               Top             =   60
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
               MaxValue        =   0
               MaxLength       =   40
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
               Caption         =   "อ้างถึงเลขที่บันทึก จน.5  "
               ForeColor       =   &H000000FF&
               Height          =   330
               Index           =   0
               Left            =   0
               TabIndex        =   17
               Top             =   90
               Width           =   1860
            End
         End
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   375
            Left            =   7230
            TabIndex        =   1
            Top             =   315
            Width           =   1335
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5505
         Left            =   135
         TabIndex        =   10
         Top             =   990
         Width           =   11310
         Begin VB.CheckBox ChkSelect 
            Height          =   225
            Left            =   150
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   240
            Width           =   225
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   10740
            Picture         =   "frmEMSS824.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   165
            Width           =   375
         End
         Begin GridEX20.GridEX grdEX 
            Height          =   4830
            Left            =   135
            TabIndex        =   3
            Top             =   540
            Width           =   10995
            _ExtentX        =   19394
            _ExtentY        =   8520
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
            FormatStyle(1)  =   "frmEMSS824.frx":0700
            FormatStyle(2)  =   "frmEMSS824.frx":085C
            FormatStyle(3)  =   "frmEMSS824.frx":090C
            FormatStyle(4)  =   "frmEMSS824.frx":09C0
            FormatStyle(5)  =   "frmEMSS824.frx":0A98
            FormatStyle(6)  =   "frmEMSS824.frx":0B50
            ImageCount      =   0
            PrinterProperties=   "frmEMSS824.frx":0C30
         End
         Begin VB.CommandButton cmdList 
            Caption         =   "อนุมัติ"
            Height          =   420
            Left            =   135
            TabIndex        =   13
            Top             =   3825
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.CommandButton Command3 
            Caption         =   "ไม่อนุมัติ"
            Height          =   420
            Left            =   1530
            TabIndex        =   14
            Top             =   3825
            Visible         =   0   'False
            Width           =   1335
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   285
            Left            =   9525
            TabIndex        =   2
            Top             =   180
            Width           =   1155
            _ExtentX        =   2037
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
            Left            =   2940
            TabIndex        =   22
            Top             =   180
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
            Left            =   390
            TabIndex        =   21
            Top             =   240
            Width           =   855
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   7635
            TabIndex        =   19
            Top             =   225
            Width           =   1860
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00000000&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   5370
            Left            =   0
            Top             =   90
            Width           =   11265
         End
      End
   End
End
Attribute VB_Name = "frmEMSS824"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS824"
Private Const SCREEN_ID = "EMSS824"
Private Const TITLE_NAME = "บันทึกอนุมัติ"

Private Enum enumTypeEditType
   EditNone = 1
   EditCheck = 2
End Enum

Private Enum sTypeCommand
   command_Select = 1  'แสดงข้อมูล
   command_Clear = 2   'เปลี่ยนเงื่อนไข
End Enum

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mScreenMode As TypeMode
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private mFlagApprove As Boolean

Private Const CONST_COL_COUNT = 16
Private Const CONST_SELECT = 0
Private Const CONST_FLAG_APPROVE_NAME = 1
Private Const CONST_PART_CODE = 2 '   หมายเลขพัสดุ
Private Const CONST_PART_NAME = 3 '   ชื่อพัสดุ
Private Const CONST_QUANTITY = 4 ' จำนวน
Private Const CONST_PRICE = 5 ' ราคาซื้อ
Private Const CONST_CURRENT_PRICE = 6 '  ราคาปัจจุบัน
Private Const CONST_LAST_SALES_PRICE = 7 '  ราคาขายทอดตลาดครั้งสุดท้าย
Private Const CONST_FLAG_DISPOSAL_NAME = 8 'FLAG ควรจำหน่ายY : ควรจำหน่ายN : ควรระงับ
Private Const CONST_OPINION_REMARK = 9 ' หมายเหตุ
Private Const CONST_APP_CREATE_USER = 10 'ผู้บันทึกอนุมัติ
Private Const CONST_APP_CREATE_DATETIME = 11 'วันที่บันทึกอนุมัติ
Private Const CONST_JN5_D_ID = 12 ' ID ของรายละเอียด จน.1
Private Const CONST_PART_ID = 13 '  ID พัสดุอื่นๆ
Private Const CONST_FLAG_DISPOSAL = 14 '  FLAG ควรจำหน่ายY : ควรจำหน่ายN : ควรระงับ
Private Const CONST_FLAG_APPROVE = 15 '   FLAG อนุมัติY : อนุมัติN : ไม่อนุมัติ

Private mOBJECT_CODE As String
Private mCheckSelect As String
Private mBudgetYear As String
Private mDocDate As String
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
     mCArray.data(i, 0) = mCase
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

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sJN_ID As String, sDoc_Date As String
Dim sDOC_NO As String
Dim sUsrCreate As String, sUsrCreateDate As String
Dim sUsrUpdate As String, sUsrUpdateDate As String
Dim errcode As Long
Dim FrmPopUp As frmEMSS830

Set FrmPopUp = New frmEMSS830
    FrmPopUp.gORG_ID = gUser.Org_ID
    FrmPopUp.gCase = gConstCaseJN5
    FrmPopUp.gService_Option = "JN5"
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sJN_ID = Trim$(FrmPopUp.gJN5_ID)
   sDOC_NO = Trim$(FrmPopUp.gDOC_NO)
   Unload FrmPopUp
   Call bSetUI(Initial)
   txtDocNo.Text = sDOC_NO
   txtDocNo.tag = sJN_ID
   mLock.UnlockUI
   Call cmdSelect_Click
   GoTo BEFORE_EXIT
Else
   Unload FrmPopUp
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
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

Call ClickCalendar(MskDate)
If Not mLock Is Nothing Then mLock.UnlockUI
MskDate.SetFocus
   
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
Dim sDocNo As String
   sDocNo = Trim$(txtDocNo.Text)
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData("E", sDocNo) Then GoTo BEFORE_EXIT
   mFlagApprove = False
   Call Enbled_Command("N", True)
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sDocNo As String
If MsgBox("ต้องการรออนุมัติใหม่ หรือไม่?", vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   sDocNo = Trim$(txtDocNo.Text)
   If Not CancelApprove_ToDB Then GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData("E", sDocNo) Then GoTo BEFORE_EXIT
   mFlagApprove = False
   Call Enbled_Command("N", True)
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
Dim in_JN5_ID As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String
Dim sMsg As String

CancelApprove_ToDB = False
sMsg = "ไม่สามารถรออนุมัติใหม่ได้"

in_JN5_ID = Trim$(txtDocNo.tag)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", in_JN5_ID) Then GoTo BEFORE_EXIT
mServiceName = "E8_CancelPartApprove"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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
ElseIf val(sData) = RET_INVALID_NOT_NULL Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sThaiDetail = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sThaiDetail, sData, vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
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

Private Function ConfirmApprove_ToDB(ByVal sMsg As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim in_JN5_ID As String, in_APPROVE_DATE As String
Dim in_USER_NAME As String, in_PART_ID As String
Dim in_JN5_D_ID As String, in_FLAG_APPROVE As String
Dim sData As String
Dim sThaiDetail As String
Dim mServiceName As String

ConfirmApprove_ToDB = False
sMsg = "ไม่สามารถ" & sMsg & "ได้"

in_JN5_ID = Trim$(txtDocNo.tag)
in_APPROVE_DATE = DateDMY2YMD(MskDate.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", in_JN5_ID) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "APPROVE_DATE", in_APPROVE_DATE) Then GoTo BEFORE_EXIT
For i = 1 To mCArray.ItemCount
   in_PART_ID = Trim$(mCArray.data(i, CONST_PART_ID))
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "PART_ID", in_PART_ID, lngCount) Then GoTo BEFORE_EXIT
   in_JN5_D_ID = Trim$(mCArray.data(i, CONST_JN5_D_ID))
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "JN5_D_ID", in_JN5_D_ID, lngCount) Then GoTo BEFORE_EXIT
   If val(mCArray.data(i, CONST_SELECT)) <> 0 Then in_FLAG_APPROVE = FLAG_Y Else in_FLAG_APPROVE = FLAG_N
   If Not modUtil.SASDAddVar_Array(gSaSc, pSASD, "FLAG_APPROVE", in_FLAG_APPROVE, lngCount) Then GoTo BEFORE_EXIT
   lngCount = lngCount + 1
Next
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ROW_COUNT", CStr(lngCount)) Then GoTo BEFORE_EXIT
mServiceName = "E8_ConfPartApprove"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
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
   If Len(sThaiDetail) > 0 Then
      gDetail = sData
      MsgBox sThaiDetail, vbExclamation
      GoTo BEFORE_EXIT
   End If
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

Private Function CheckData_BeforeSave() As Boolean
On Error GoTo ErrHandle
Dim sAppDate As String
Dim sJN5Date As String
CheckData_BeforeSave = False
If Not Validate_Date(MskDate.Text, True, , "วันที่อนุมัติ", , True) Then
   mLock.UnlockUI
   If MskDate.enabled Then MskDate.SetFocus
   GoTo BEFORE_EXIT
ElseIf Not Validate_Date_InBudgetYear(MskDate, mBudgetYear) Then
   mLock.UnlockUI
   If MskDate.enabled Then MskDate.SetFocus
   GoTo BEFORE_EXIT
End If
sAppDate = MskDate.Text
sJN5Date = mDocDate
If sJN5Date <> "" Then
   sJN5Date = ThaiDate(sJN5Date)
   sJN5Date = DateDMY2YMD(sJN5Date)
   sJN5Date = Replace(sJN5Date, "-", "")
   sAppDate = DateDMY2YMD(sAppDate)
   sAppDate = Replace(sAppDate, "-", "")
End If

If val(sJN5Date) > val(sAppDate) Then
   sJN5Date = ThaiDate(mDocDate)
   Call GetResMsg(0, "วันที่อนุมัติต้องไม่น้อยกว่าวันที่ทำ จน.5 (" & sJN5Date & ")", , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If MskDate.enabled Then MskDate.SetFocus
   GoTo BEFORE_EXIT
End If
CheckData_BeforeSave = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpDocNo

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sDocNo As String
sDocNo = Trim$(txtDocNo.Text)
   If mScreenMode.Mode = Add Then
      If Not CheckData_BeforeSave Then GoTo BEFORE_EXIT
      If Not ConfirmApprove_ToDB("อนุมัติ") Then GoTo BEFORE_EXIT
   End If
   mScreenMode.Mode = Initial
   mCArray.Clear
   mCGridEx.Rebind
   Call bSetUI(mScreenMode.Mode)
   If Not LoadData("E", sDocNo) Then GoTo BEFORE_EXIT
   If mFlagApprove = True Then
      Call Enbled_Command(FLAG_Y, False)
   Else
      Call Enbled_Command(FLAG_N, True)
   End If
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

If Trim$(txtDocNo.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่บันทึกข้อความ จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If txtDocNo.enabled Then txtDocNo.SetFocus
   GoTo BEFORE_EXIT
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData(ByVal sServiceOption As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim sMsgThai As String
Dim i As Long
Dim mServiceName As String
Dim blnFlagNotAll As Boolean
Dim in_JN5_ID As String, in_BUDGET_YEAR As String
Dim in_FLAG_YEARLY As String, in_FLAG_APPROVE As String
Dim in_APPROVE_DATE As String, in_APP_CREATE_USER As String
Dim in_APP_CREATE_DATETIME As String
mFlagApprove = False
LoadData = False
mCArray.Clear
mCGridEx.DataClear

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceOption) Then GoTo BEFORE_EXIT

If sServiceOption = "S" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN5_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_LstPartApprove"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   LoadData = False
   Call Enbled_Command("N", False)
   Call GetResMsg(0, GetMsg(No_Data_Found, "อ้างถึงเลขที่บันทึก จน.5"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
ElseIf val(sData) = RET_INVALID_PRECONDITION Then
   sMsgThai = gSaSc.SASDGetValue(rcode, RET_MSG_TH)
   Call GetResMsg(0, GetMsg(Invalid_Data, , "  เนื่องจาก" & sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

in_JN5_ID = SASDGetValue(gSaSc, rcode, "JN5_ID")
mBudgetYear = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
in_FLAG_APPROVE = SASDGetValue(gSaSc, rcode, "FLAG_APPROVE")
in_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")
in_APP_CREATE_USER = SASDGetValue(gSaSc, rcode, "APP_CREATE_USER")
in_APP_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "APP_CREATE_DATETIME")
mDocDate = SASDGetValue(gSaSc, rcode, "DOC_DATE")
If in_FLAG_APPROVE = FLAG_Y Then mFlagApprove = True Else mFlagApprove = False
in_APPROVE_DATE = ThaiDate(in_APPROVE_DATE, True)
in_APP_CREATE_DATETIME = ThaiDate(in_APP_CREATE_DATETIME)
txtDocNo.tag = in_JN5_ID
If Trim$(in_APPROVE_DATE) <> "" Then
   MskDate.Text = in_APPROVE_DATE
Else
   MskDate.Text = gConstMskDate
End If

sData = gSaSc.SASDGetValue(rcode, ROW_COUNT)
Rowcount = val(sData)
ReDim pData(CONST_COL_COUNT - 1) As String

For i = 0 To Rowcount - 1
   
   pData(CONST_FLAG_APPROVE) = SASDGetValue_Array(gSaSc, rcode, "FLAG_APPROVE", i)
   
   pData(CONST_PART_CODE) = SASDGetValue_Array(gSaSc, rcode, "PART_CODE", i)
   pData(CONST_PART_NAME) = SASDGetValue_Array(gSaSc, rcode, "PART_NAME", i)
   pData(CONST_QUANTITY) = SASDGetValue_Array(gSaSc, rcode, "QUANTITY", i)
   pData(CONST_QUANTITY) = Format_Number(pData(CONST_QUANTITY), 0, True)
   pData(CONST_PRICE) = SASDGetValue_Array(gSaSc, rcode, "PRICE", i)
   pData(CONST_PRICE) = Format_Number(pData(CONST_PRICE), 2, True)
   pData(CONST_CURRENT_PRICE) = SASDGetValue_Array(gSaSc, rcode, "CURRENT_PRICE", i)
   pData(CONST_CURRENT_PRICE) = Format_Number(pData(CONST_CURRENT_PRICE), 2, True)
   pData(CONST_LAST_SALES_PRICE) = SASDGetValue_Array(gSaSc, rcode, "LAST_SALES_PRICE", i)
   pData(CONST_LAST_SALES_PRICE) = Format_Number(pData(CONST_LAST_SALES_PRICE), 2, True)
   pData(CONST_OPINION_REMARK) = SASDGetValue_Array(gSaSc, rcode, "OPINION_REMARK", i)
   pData(CONST_APP_CREATE_USER) = in_APP_CREATE_USER
   pData(CONST_APP_CREATE_DATETIME) = in_APP_CREATE_DATETIME
   pData(CONST_JN5_D_ID) = SASDGetValue_Array(gSaSc, rcode, "JN5_D_ID", i)
   pData(CONST_PART_ID) = SASDGetValue_Array(gSaSc, rcode, "PART_ID", i)
   pData(CONST_FLAG_DISPOSAL) = SASDGetValue_Array(gSaSc, rcode, "FLAG_DISPOSAL", i)
   
   If Trim$(pData(CONST_FLAG_DISPOSAL)) = FLAG_Y Then
      pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_Y
   Else
      pData(CONST_FLAG_DISPOSAL_NAME) = gConstFLAG_OFFICER_DISPOSAL_N
   End If
   
   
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
   Dim iRow As Integer
   Call CheckGrid
   If grdEX.Row > 0 Then
      iRow = grdEX.Row
      grdEX.Row = 0
      grdEX.Row = iRow
   End If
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
   If Not LoadData("E", Trim$(txtDocNo.Text)) Then
      mLock.UnlockUI
      If txtDocNo.enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   End If
   If mFlagApprove Then
      Call Enbled_Command("Y", False)
   Else
      Call Enbled_Command("N", True)
   End If
   Call LockScreenDisPlay(False)
   Call Change_CmdSelect(command_Clear)
   mLock.UnlockUI
   If grdEX.ItemCount > 0 Then
      If grdEX.enabled Then grdEX.SetFocus
   Else
      If fraSearch.enabled And txtDocNo.enabled Then txtDocNo.SetFocus
   End If
Else  ' Clear ข้อมูล
   txtDocNo.Text = ""
   txtDocNo.tag = ""
   mFlagApprove = False
   Change_Check_Box (EditNone)
   mCArray.Clear
   mCGridEx.Rebind
   MskDate.Text = gConstMskDate
   Call LockScreenDisPlay(True)
   ChkSelect.value = 0
   Call Enbled_Command("N", False)
   Call Change_CmdSelect(command_Select)
   mLock.UnlockUI
  If txtDocNo.enabled Then txtDocNo.SetFocus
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
cmdFind.enabled = blnLock And cBoolTag(mCheckSelect)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Sub Enbled_Command(ByVal sStatus As String, blncmdAdd As Boolean)
On Error GoTo ErrHandle

If sStatus = "Y" Then
   cmdAdd.enabled = False
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)     ' True
   lblStatus.Caption = " ***** สถานะ อนุมัติแล้ว *****"
Else
   If blncmdAdd Then
      cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   Else
      cmdAdd.enabled = blncmdAdd
   End If
   cmdDelete.enabled = False
   lblStatus.Caption = ""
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
   Set frmEMSS824 = Nothing
    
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
   Call Change_CmdSelect(command_Select)
   Call Enbled_Command("N", False)
   mFlagApprove = False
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
    cmdDelete.tag = gE8_CMD_WAIT_APPROVE ' รออนุมัติ
    cmdFind.tag = gE8_CMD_SERACH ' ค้นหา
'    Call SetTagPermission(Me, mOBJECT_CODE, True)
    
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
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/ไม่อนุมัติ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "พัสดุ", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ชื่อพัสดุ", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ราคาซื้อหรือได้มา", 2, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาที่เหลือในปัจจุบัน", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาขายทอดตลาดครั้งสุดท้าย", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ควรจำหน่าย/ระงับ", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ความเห็น", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้บันทึก", 2, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "JN5_D_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_DISPOSAL", 0, jgexAlignCenter, jgexNoButton, , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_APPROVE", 0, jgexAlignCenter, jgexNoButton, , False)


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
               If UI.Name = MskDate.Name Then
                  UI.TabStop = False
                  UI.enabled = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSelect.Name Or UI.Name = cmdFind.Name Then
                  UI.enabled = cBoolTag(mCheckSelect)  'True
                  UI.Visible = True
               ElseIf UI.Name = cmdExit.Name Then
                  UI.enabled = True
                  UI.Visible = True
               ElseIf UI.Name = cmdDelete.Name Or UI.Name = cmdAdd.Name Or UI.Name = cmdCalen.Name Then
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
               If UI.Name = MskDate.Name Then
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
               ElseIf UI.Name = cmdSelect.Name Or UI.Name = cmdFind.Name Then
                  UI.enabled = False
                  UI.Visible = True
               Else
                  UI.enabled = False
                  UI.Visible = False
               End If
            End If
         Next
         
      Case Enum_ScrMode.edit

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
               If UI.Name = MskDate.Name Then
                  'UI.TabStop = False
               End If
            ElseIf TypeOf UI Is CommandButton Then
               If UI.Name = cmdSave.Name Or UI.Name = cmdCancel.Name Or UI.Name = cmdCalen.Name Then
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
BEFORE_EXIT:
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

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle


Call bSetUI(Initial)
mFlagApprove = False
Change_Check_Box (EditNone)
mCArray.Clear
mCGridEx.Rebind
mBudgetYear = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtDocNo.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "อ้างถึงเลขที่บันทึก จน.5"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDocNo.enabled Then txtDocNo.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not (cmdSelect.enabled Or cBoolTag(mCheckSelect)) Then
         Call ShowMsgbox_NoPermission(TITLE_NAME)
         GoTo BEFORE_EXIT
      End If
      mLock.UnlockUI
      Call cmdSelect_Click
   End If
End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
