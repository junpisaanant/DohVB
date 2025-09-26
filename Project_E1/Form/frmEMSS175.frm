VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   ClientHeight    =   7380
   ClientLeft      =   -285
   ClientTop       =   180
   ClientWidth     =   15240
   LinkTopic       =   "Form1"
   ScaleHeight     =   7380
   ScaleWidth      =   15240
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   90
      TabIndex        =   20
      Top             =   6660
      Width           =   11445
      Begin VB.CommandButton cmdClone 
         Caption         =   "สำเนาอัตรากำลังปีต่อไป"
         Height          =   375
         Left            =   6300
         TabIndex        =   15
         Top             =   45
         Width           =   2055
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   5040
         TabIndex        =   14
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   10
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1260
         TabIndex        =   11
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2520
         TabIndex        =   12
         Top             =   45
         Width           =   1215
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8685
         TabIndex        =   16
         Top             =   45
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   3780
         TabIndex        =   13
         Top             =   45
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10080
         TabIndex        =   17
         Top             =   45
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   19
         Top             =   45
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6630
      Left            =   105
      TabIndex        =   18
      Top             =   0
      Width           =   11550
      Begin VB.CommandButton cmdDetail 
         Caption         =   "รายละเอียด"
         Height          =   375
         Left            =   4170
         TabIndex        =   9
         Top             =   6120
         Width           =   1935
      End
      Begin VB.CommandButton cmdFramePattern 
         Caption         =   "รูปแบบอัตรากำลัง"
         Height          =   375
         Left            =   2160
         TabIndex        =   8
         Top             =   6120
         Width           =   1935
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   180
         TabIndex        =   21
         Top             =   135
         Width           =   11115
         Begin VB.OptionButton rdbOrg 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ศูนย์เครื่องจักรกล"
            Height          =   285
            Left            =   1410
            TabIndex        =   4
            Top             =   660
            Width           =   1590
         End
         Begin VB.OptionButton rdbAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ทั้งหมด"
            Height          =   285
            Left            =   510
            TabIndex        =   3
            Top             =   660
            Value           =   -1  'True
            Width           =   1365
         End
         Begin VB.CheckBox chkFlagCurrent 
            BackColor       =   &H00FFFFFF&
            Caption         =   "กรอบอัตรากำลังล่าสุด"
            Height          =   315
            Left            =   4965
            TabIndex        =   2
            Top             =   270
            Width           =   1860
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   330
            Left            =   3795
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdSelect 
            Caption         =   "แสดงข้อมูล"
            Height          =   315
            Left            =   7350
            TabIndex        =   7
            Top             =   660
            Width           =   1410
         End
         Begin EMS.SmartTextBox txtDescAddress 
            Height          =   315
            Left            =   4230
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   660
            Width           =   2700
            _ExtentX        =   4763
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   3030
            TabIndex        =   0
            Top             =   270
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   285
            Left            =   3030
            TabIndex        =   5
            Top             =   660
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   503
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrderNo 
            Height          =   315
            Left            =   4260
            TabIndex        =   1
            Top             =   270
            Width           =   525
            _ExtentX        =   926
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   1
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
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อัตรากำลังประจำปี "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   1680
            TabIndex        =   26
            Top             =   270
            Width           =   1290
         End
         Begin VB.Label lblOrderNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ครั้งที่ "
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   3810
            TabIndex        =   25
            Top             =   270
            Width           =   420
         End
         Begin VB.Label lblFramePattern 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "กรอบอัตรากำลังล่าสุด : ปีงบประมาณ 2553 ครั้งที่ 1"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6960
            TabIndex        =   22
            Top             =   270
            Width           =   3945
         End
      End
      Begin GridEX20.GridEX GridEX 
         Height          =   4800
         Left            =   150
         TabIndex        =   23
         Top             =   1260
         Width           =   11115
         _ExtentX        =   19606
         _ExtentY        =   8467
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
         FormatStyle(1)  =   "frmEMSS175.frx":0000
         FormatStyle(2)  =   "frmEMSS175.frx":015C
         FormatStyle(3)  =   "frmEMSS175.frx":020C
         FormatStyle(4)  =   "frmEMSS175.frx":02C0
         FormatStyle(5)  =   "frmEMSS175.frx":0398
         FormatStyle(6)  =   "frmEMSS175.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS175.frx":0530
      End
      Begin VB.CommandButton cmdEqGrp 
         Caption         =   "กลุ่มกรอบอัตรากำลัง"
         Height          =   375
         Left            =   150
         TabIndex        =   27
         Top             =   6120
         Width           =   1935
      End
      Begin VB.Shape Shape2 
         BackColor       =   &H00D1F1F0&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   780
         Left            =   495
         Top             =   5040
         Width           =   9510
      End
   End
End
Attribute VB_Name = "frmEMSS175"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'frame.width = 11550
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175"
Private Const SCREEN_ID = "EMSS175"
Private Const TITLE_NAME = "บันทึกกรอบอัตรากำลังเครื่องจักรกล"
Private mShowCaption As String

Private Enum sTypeCommand
   command_Select = 2  'แสดงข้อมูล
   command_Clear = 3  'เปลี่ยนเงื่อนไข
End Enum

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private mFlagRenderGrid As Boolean

Private iMode As TypeMode
Private iModeOld As TypeMode

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mGridEX2 As CGridEX
Private mArray2 As CgrdArray

Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mavarData() As String
Private mRowCount As Long
Private mIn_Out As String

Private mEqFrameID As String
Private mBudgetYear As String
Private mOrderNo As String
Private mFlagCurrent  As String
Private mCurrentOrderNo As String
Private mCreateUser As String
Private mCreateDatetime As String
Private mUpdateUser As String
Private mUpdateDatetime As String

Private mTmpOrgID As String
Private mFlagSearch As Boolean

Private mOrgId As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String

Private mOrgCodeFull As String

Dim mDataHeader() As String
Dim mDataHeaderCodeArr() As String
Dim mTmpColumnCount As Long
Dim mColumnDefaultCount As Long
Dim mColumnCount As Long
Dim mFlagCheckSetFocus As Boolean

Dim mData() As String
Dim mData2() As String


Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_EQ_FRAME_GRP_NAME = 1
Private Const CONST_EQ_FRAME_GRP_ID = 2
Private Const CONST_EQ_FRAME_GRP_DESC = 3
Private Const CONST_RENT_CODE = 4
Private Const CONST_RENT_GROUP_NAME = 5
Private Const CONST_RECORD_TYPE = 6
Private Const CONST_COL_COUNT_DEFAULT = 7

Private Const CONST_COL_COUNT_HEADER_COLUMN = 2
Private Const CONST_EQ_SET_TYPE_CODE = 0
Private Const CONST_EQ_SET_TYPE_NAME = 1

Private Const CONST_D_EQ_TYPE_CODE = 0
Private Const CONST_D_EQ_TYPE_NAME = 1
Private Const CONST_D_RENT_GROUP_CODE = 2
Private Const CONST_D_RENT_GROUP_NAME = 3
Private Const CONST_D_EQ_SET_TYPE_CODE = 4
Private Const CONST_D_QUANTITY = 5
Private Const CONST_D_EQ_FRAME_GRP_NAME = 6
Private Const CONST_D_EQ_FRAME_GRP_ID = 7
Private Const CONST_D_RECORD_TYPE = 8

Private Const CONST_COL_COUNT = 8
Private Const CONST_EQ_FRAME_ID = 3
Private Const CONST_BUDGET_YEAR = 0
Private Const CONST_ORDER_NO = 1
Private Const CONST_FLAG_CURRENT = 2
Private Const CONST_CREATE_USER = 4
Private Const CONST_CREATE_DATETIME = 5
Private Const CONST_UPDATE_USER = 6
Private Const CONST_UPDATE_DATETIME = 7


Private mCheckSelect As String
Private mOBJECT_CODE As String
Private pModeReport As Boolean
Private frmMyEMSS183 As frmEMSS175d
Private mbCheckCurrentChange As Boolean


Public Property Let gOBJECT_CODE(pdata As String)
      mOBJECT_CODE = pdata
End Property

Public Property Let ShowCaption(pdata As String)
   mShowCaption = pdata
End Property

Public Property Get ShowCaption() As String
   ShowCaption = mShowCaption
End Property

Public Property Let pIn_Out(pdata As String)
   mIn_Out = pdata
End Property

Public Property Get gBUDGET_YEAR() As String
   gBUDGET_YEAR = mBudgetYear
End Property
Public Property Get gORDER_NO() As String
   gORDER_NO = mOrderNo
End Property

Private Sub chkFlagCurrent_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   mbCheckCurrentChange = True
   If iMode.Mode = Ready Then
      If val(chkFlagCurrent.value) <> 0 Then
         'check = true
         txtBudgetYear.Locked = True
         txtOrderNo.Locked = True
         txtBudgetYear.Text = mBudgetYear
         txtOrderNo.Text = mCurrentOrderNo
         
      Else
         txtBudgetYear.Locked = False
         txtOrderNo.Locked = False
         txtOrderNo.Text = ""
         mLock.UnlockUI
         txtOrderNo.SetFocus
      End If
   End If
   If iMode.Mode <> Ready And iMode.Mode <> Initial Then GoTo BEFORE_EXIT
   
   Call ClearGrid
   iMode.Mode = Initial

   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
   
     
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagCurrent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ChkCurrentOrderNo() As String
On Error GoTo ErrHandle
   
   
   ChkCurrentOrderNo = vbUnchecked

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChkCurrentOrderNo")
   Err.Raise gErrhandler.LastErrNo, "ChkCurrentOrderNo", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode.Mode = Add
   Call SetMode(Me, iMode.Mode)
   Call ClearField
   mArray.Clear
   mGridEX.Rebind
   
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
     
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtBudgetYear.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub MycmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Screen.MousePointer = vbHourglass
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   iMode.Mode = Initial
   Call SetMode(Me, iMode.Mode)
   Call manageButton(iMode.Mode)
   Call manageObject(iMode.Mode)
   Call ClearField
   Call ClearGrid
   
   
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If

   lblFramePattern.Caption = "กรอบอัตรากำลังล่าสุด : -"
   mCurrentOrderNo = ""
   mBudgetYear = ""
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUp_Add()
'On Error GoTo ErrHandle
'Dim Errcode As Long
'Dim frm As frmEMSS175_1
'
'Set frm = New frmEMSS175_1
'   Set frm.gArrayMaster = mCArray
'   frm.gCase = "ADD"
'   frm.gORG_ID = Trim$(MskAddress.tag)
'   frm.gBUDGET_YEAR = Trim$(txtYear.Text)
'   frm.Show vbModal
'   If FRM.gConfirmOK Then
'      Unload FRM
'      If Not LoadData(Errcode) Then GoTo BEFORE_EXIT
'      If Errcode = RET_DATA_NOT_FOUND Or Errcode = ERR_CODE_NO_DATA Then
'         Call GetResMsg(0, "เงื่อนไขที่เลือก ยังไม่เคยบันทึกกรอบอัตรากำลังเครื่องจักรกล " & vbNewLine & "กรุณาเพิ่มรายการเครื่องจักรกล", , vbInformation, MSG_TITLE_INFORMATION)
'      End If
'      Call Enbled_Command(Errcode)
'      Call LockScreenDisPlay(True)
'      Call Change_CmdSelect(command_Clear)
'      mLock.UnlockUI
'      If grdEX.ItemCount > 0 Then
'         If grdEX.Enabled Then grdEX.SetFocus
'      Else
'         If cmdAdd.Enabled Then cmdAdd.SetFocus
'      End If
'
'   Else
'       Unload FRM
'   End If
     'Unload frm
   
'BEFORE_EXIT:
'   If Not frm Is Nothing Then Set frm = Nothing
'   Exit Sub
'ErrHandle:
'   If Not frm Is Nothing Then Set frm = Nothing
'   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUp_Add")
'   Err.Raise gErrhandler.LastErrNo, "ShowPopUp_Add", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'Call bSetUI(Initial)
   
   If iMode.Mode = Add Then
      iMode.Mode = Initial
      Call SetMode(Me, iMode.Mode)
      Call ClearField_NonClear_Header
   
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
      
   Else
      mArray.Clear
      mGridEX.Rebind
   
      mFlagSearch = True
      If GetData Then
         iMode.Mode = Ready
         Call SetMode(Me, iMode.Mode)
         Call manageObject(iMode.Mode)
         Call manageButton(iMode.Mode)
      Else
      
      End If
      iMode.Mode = Ready
      Call SetMode(Me, iMode.Mode)
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
      
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   'cmdAdd.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdClone_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS175_5
   Set frm = New frmEMSS175_5
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
   End If

   Unload frm


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClone_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
'Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdDelete_Click
   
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




Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frmMyEMSS183 = New frmEMSS175d

   Let frmMyEMSS183.gEQ_FRAME_ID = mEqFrameID
   frmMyEMSS183.CAN_EDIT = iMode.Mode = edit
   frmMyEMSS183.BUDGET_YEAR = mBudgetYear
   frmMyEMSS183.ORDER_NO = mOrderNo
   frmMyEMSS183.CURRENT_FLAG = mCurrentOrderNo
   Load frmMyEMSS183
   frmMyEMSS183.Show vbModal
   
   pModeReport = frmMyEMSS183.gMODE_REPORT

   If frmMyEMSS183.NO_SAVE Then GoTo BEFORE_EXIT
   
   Call GetColumnHeader
   Call GetEquipFrameData
   Call InitGrid
   Call GetData
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFramePattern_Click")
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
   
   iMode.Mode = edit
   Call SetMode(Me, iMode.Mode)
   
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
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


Private Sub cmdEqGrp_Click()
On Error GoTo ErrHandle
   
   Dim frm As frmEMSS175_1
   Set frm = New frmEMSS175_1
   
   frm.mEQ_FRAME_ID = mEqFrameID
   Load frm
   
   frm.Show vbModal
   
   
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqGrp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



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

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Call ShowPopUpOrg_Addresss(MskAddress, txtDescAddress)
  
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
   Dim frm As frmEMSS229
   Dim sData As String

'   If Not mLock.LockUI Then
'      Exit Sub
'   End If

   Set frm = New frmEMSS229

   frm.gService_Type = SERVICE_OPTION_D
   frm.gAmphur_Level = AMPHUR_LEVEL_N
   frm.gStatus = ACTIVE_CODE
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      MskAddress.Text = Format_Org(sData)
      txtDescAddress.Text = frm.gORG_NAME
      MskAddress.tag = frm.gORG_ID
      mTmpOrgID = frm.gORG_ID
   End If
   mLock.UnlockUI
   If MskAddress.enabled Then MskAddress.SetFocus
   Unload frm

BEFORE_EXIT:
   'If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If



'On Error GoTo ErrHandle
'Dim frm As frmEMSS815
'Dim sOrgCode As String
'
'Set frm = New frmEMSS815
'
''frm.gAMPHUR_LEVEL = "Y"
''frm.gService_Type = gUser.Org_Level
'''FRM.gService_Option = gOrgIntType.Internal
''frm.gWITH_IN_ORG_LOGIN = FLAG_N
''frm.gINCLUDE_SUB_ORG = FLAG_Y
''frm.gCase = gConstCaseE8_EMSS808
''frm.gSCREEN_ID = "EMSS815"
''frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
'frm.Show vbModal
'If Not frm.SelectCancel Then
'   sOrgCode = frm.gORG_CODE
'   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
'   mskAd.Text = sOrgCode
'   mskAd.tag = frm.gORG_ID
'   mTmpOrgID = frm.gORG_ID
'   txtDescAddress.Text = frm.gORG_NAME
'   mLock.UnlockUI
'   If mskAd.enabled Then mskAd.SetFocus
'End If
'
'Unload frm
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
'   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub





Private Sub cmdFramePattern_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS175_3
   Set frm = New frmEMSS175_3
   
   frm.CAN_EDIT = (iMode.Mode = edit)
   
   Let frm.gEQ_FRAME_ID = mEqFrameID

   Load frm
   frm.Show vbModal



   If Not frm.SelectCancel Then
      Call GetData
   End If

   Unload frm
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFramePattern_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim mClsReport As clsPrintGrid
   Dim errCode As Long
   Dim strHeader As String
   Dim strCondition As String
'#############  Load Form Preview ################

  Load frmPreviewDialog

   Set mClsReport = New clsPrintGrid
   Set mClsReport.VSPrinter = frmPreviewDialog.mSVSP
   Set mClsReport.InitGrid = mGridEX
   mClsReport.set_SCREEN_ID = SCREEN_ID
   
   
      
   
   mBudgetYear = Trim$(txtBudgetYear.Text)
   mOrderNo = Trim$(txtOrderNo.Text)
   mOrgCode = Trim$(MskAddress.Text)
   mOrgName = Trim$(txtDescAddress.Text)
   
   If mOrgCode <> gConstOrgAddressFormat Then
      strCondition = "เงื่อนไข : " & "ศูนย์เครื่องจักรกล" & " " & mOrgCode & " " & mOrgName
   Else
      strCondition = ""
   End If
   
   strHeader = "อัตรากำลังประจำปีงบประมาณ " & mBudgetYear & " ครั้งที่" & mOrderNo
   If val(chkFlagCurrent.value) <> 0 Then strHeader = strHeader & "(กรอบอัตรากำลังล่าสุด)"
   
   mClsReport.SET_ORIENTATION = orLandscape
   mClsReport.set_CONDITION = strCondition
   mClsReport.set_TITLE_NAME = strHeader
   frmPreviewDialog.mSVSP.SaveFile = False


   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT

  frmPreviewDialog.Show vbModal, Me


BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
 '  If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   If iMode.Mode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
      iMode.Mode = Ready
      Call SetMode(Me, iMode.Mode)
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
      iMode.Mode = Ready
      Call SetMode(Me, iMode.Mode)
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
   End If
   
   iMode.Mode = Ready
   
   Call LoadData
   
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


Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sDetail As String

   Dim frm As frmEMSS175s
   Set frm = New frmEMSS175s
   'frm.ShowAllOrg = False
   Load frm
   frm.Show vbModal

   mEqFrameID = ""

   If frm.SelectCancel Then GoTo BEFORE_EXIT
   
   mEqFrameID = frm.gEQ_FRAME_ID
   mBudgetYear = frm.gBUDGET_YEAR
   mOrderNo = frm.gORDER_NO
   mFlagCurrent = frm.gFLAG_CURRENT
   mCreateUser = frm.gCREATE_USER
   mCreateDatetime = frm.gCREATE_DATETIME
   mUpdateUser = frm.gUPDATE_USER
   mUpdateDatetime = frm.gUPDATE_DATETIME
   
   txtBudgetYear.Text = mBudgetYear
   txtOrderNo.Text = mOrderNo
   If mFlagCurrent = ACTIVE_CODE Then
      chkFlagCurrent.value = Checked
   Else
      chkFlagCurrent.value = Unchecked
   End If
   iMode.Mode = Ready
   Call SetMode(Me, iMode.Mode)
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)



   Unload frm


   Call LoadData

      
   If rdbAll.value Then
      MskAddress.enabled = False
      cmdFind.enabled = False
      txtDescAddress.enabled = False
   Else
      MskAddress.enabled = True
      cmdFind.enabled = True
      txtDescAddress.enabled = True
   End If
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub


Private Function LoadData(Optional bShowDatanotFound As Boolean = False)
On Error GoTo ErrHandle
  
   Dim sDetail As String
   
   If Not Validate_Data Then GoTo BEFORE_EXIT
   
   mFlagSearch = False
   
   If GetEquipFrameData Then
      If GetData(bShowDatanotFound) Then
         iMode.Mode = Ready
      Else
         iMode.Mode = Initial
      End If
   Else
      iMode.Mode = Initial
   End If
   
   Call SetMode(Me, iMode.Mode)
   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
   If rdbAll.value Then
      MskAddress.enabled = False
      cmdFind.enabled = False
      txtDescAddress.enabled = False
   Else
      MskAddress.enabled = True
      cmdFind.enabled = True
      txtDescAddress.enabled = True
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function
Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
Dim errCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call LoadData(True)
   
   mFlagCheckSetFocus = True
      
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


Private Function GetEquipFrameData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pdata() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sFlagCurrent As String
Dim sFlagCurrentTmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim RowCount As Long

Dim cls As clsPipeData
Dim i As Long

   GetEquipFrameData = False

   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", Trim$(txtOrderNo.Text)) Then GoTo BEFORE_EXIT
   
   If chkFlagCurrent.value = Checked Then
      sFlagCurrent = ACTIVE_CODE
   Else
      sFlagCurrent = ""
   End If
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_CURRENT", Trim$(sFlagCurrent)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "E1_LstEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กรอบอัตรากำลังเครื่องจักรกล") Then
      mArray.Clear
      mGridEX.Rebind
      Call ClearField_NonClear_Header
      GoTo BEFORE_EXIT
   End If
   

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_EQ_FRAME_ID, "EQ_FRAME_ID")
   
   Call cls.SetValue(CONST_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(CONST_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(CONST_FLAG_CURRENT, "FLAG_CURRENT")
   Call cls.SetValue(CONST_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(CONST_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(CONST_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(CONST_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
   
   ReDim pdata(CONST_COL_COUNT - 1) As String
 
   For i = 1 To RowCount
      sFlagCurrent = ""
   
      mEqFrameID = cls.GetValue(CONST_EQ_FRAME_ID)
      mBudgetYear = cls.GetValue(CONST_BUDGET_YEAR)
      mOrderNo = cls.GetValue(CONST_ORDER_NO)
      mFlagCurrent = cls.GetValue(CONST_FLAG_CURRENT)
   
   Next i
   
   GetEquipFrameData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipFrameData")
   Err.Raise gErrhandler.LastErrNo, "GetEquipFrameData", gErrhandler.LastErrMsg
End Function



Private Sub LockScreenDisPlay(ByVal blnLock As Boolean)
On Error GoTo ErrHandle

'fraKey.Enabled = Not blnLock
cmdFind.enabled = Not blnLock


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LockScreenDisPlay")
   Err.Raise gErrhandler.LastErrNo, "LockScreenDisPlay", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
ValidateData = False


If MskAddress.Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
   MskAddress.Text = sOrgCode & "-" & sOrgSubCode
End If
If Not Validate_MskOrgAddress(MskAddress, True, "หน่วยงาน") Then
   mLock.UnlockUI
   If MskAddress.enabled Then MskAddress.SetFocus
   GoTo BEFORE_EXIT
Else
   If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then
      mLock.UnlockUI
      If MskAddress.enabled Then MskAddress.SetFocus
      GoTo BEFORE_EXIT
   End If
End If


ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pdata As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pdata, 1, 3)
sOrgSubCode = Mid$(pdata, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pTmpOrgID As String
Dim pdata(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescAddress.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pdata(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pdata(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pdata(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pdata(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pdata(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pdata(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
pdata(6) = ""
pdata(7) = ""
pdata(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pdata(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pdata(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
pTmpOrgID = Trim$(pdata(0))
mskAd.tag = pTmpOrgID
mTmpOrgID = pTmpOrgID
txtDescAddress.Text = pdata(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub Enbled_Command(ByVal errCode As Long)
On Error GoTo ErrHandle

   cmdAdd.Visible = True
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Visible = True
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Visible = True
   cmdDelete.enabled = cBoolTag(cmdDelete.tag)
   cmdClone.Visible = True
   cmdClone.enabled = cBoolTag(cmdClone.tag)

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

    frmMain.cStatusBar1.FormNo = SCREEN_ID
    frmMain.lblScreenName.Caption = TITLE_NAME
   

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

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEX Is Nothing Then Set mCGridEX = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   If Not frmEMSS175 Is Nothing Then Set frmEMSS175 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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

   iMode.Mode = Initial


   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdClone.tag = "COPY"

   
   Call InitForm_Style(Me, True, True)
   Call SetMode(Me, iMode.Mode)


   Call manageObject(iMode.Mode)
   
   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray
   
   Call mArray2.init(CONST_COL_COUNT_HEADER_COLUMN)
   
   Call GetColumnHeader

   Call InitGrid

    lblFramePattern.Caption = "กรอบอัตรากำลังล่าสุด : -"

   Call manageButton(Initial)
   rdbOrg.ForeColor = &H80000012
   MskAddress.enabled = False
   cmdFind.enabled = False
   txtDescAddress.enabled = False
   rdbAll.value = True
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

Private Sub SETUI()
On Error GoTo ErrHandle

   MskAddress.Text = gUser.Org_Code + "-" + gUser.Org_SubCode
   MskAddress.tag = gUser.Org_ID
   txtDescAddress.Text = gUser.Org_Name

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()

On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim mHeaderDesc As String
Dim tmpCOlCOunt As Long
Dim i As Long

Dim fmtCon As JSFmtCondition
Dim fmtCon2 As JSFmtCondition
Dim pColumnDefaultCount As Long
Dim pColumnHeaderCount As Long
Dim pTotalColumn As Long

Call Grid_Init_Default(GridEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 1, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "TYPE", 1, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 1, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "RECORD_TYPE", 1, jgexAlignLeft, , , False)

tmpCOlCOunt = mTmpColumnCount
If tmpCOlCOunt > 0 Then
   For i = 1 To tmpCOlCOunt
      mHeaderDesc = mArray2(i, 1)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, mHeaderDesc, 1, jgexAlignRight)
   Next
End If

m_TotalWidth = 9

Call CrateGrid(GridEX, m_GXColumns, m_TotalWidth, 350)

Set mGridEX = New CGridEX
Set mArray = New CgrdArray


pColumnDefaultCount = val(CONST_COL_COUNT_DEFAULT)
mColumnDefaultCount = pColumnDefaultCount
pColumnHeaderCount = mTmpColumnCount

pTotalColumn = pColumnDefaultCount + pColumnHeaderCount

mColumnCount = pTotalColumn 'ใส่ จำนวน Column ทั้งหมดเพื่อ Render ตอนมี Data

Call mArray.init(mColumnCount)
Call mGridEX.InitObject(GridEX, mArray, , False)

GridEX.Columns(CONST_SEQ_NUMBER + 1).Width = 1000
GridEX.Columns(CONST_EQ_FRAME_GRP_NAME + 1).Width = 2000
GridEX.Columns(CONST_RENT_CODE + 1).Width = 1395
GridEX.Columns(CONST_RENT_GROUP_NAME + 1).Width = 3570




If tmpCOlCOunt > 0 Then
   tmpCOlCOunt = tmpCOlCOunt + pColumnDefaultCount
   For i = 8 To tmpCOlCOunt
      GridEX.Columns(i).Width = 1000
      GridEX.Columns(i).EditType = jgexEditTextBox
   Next
End If

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = False
GridEX.AllowEdit = False
   
   Set fmtCon = GridEX.FmtConditions.Add(CONST_RECORD_TYPE + 1, jgexEqual, "2")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True
   
   Set fmtCon = GridEX.FmtConditions.Add(2, jgexEqual, "ผลรวมทั้งหมด")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.ForeColor = vbRed
   fmtCon.FormatStyle.FontBold = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg

End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle

         cmdAdd.Visible = True
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = True
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.Visible = True
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)
         cmdExit.Visible = True
         cmdClone.Visible = True
         cmdClone.enabled = cBoolTag(cmdClone.tag)

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function


Private Sub MskAddress_Change()
On Error GoTo ErrHandle


   If iMode.Mode <> Ready Then GoTo BEFORE_EXIT
   Call ClearGrid
   iMode.Mode = Initial

   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
   mTmpOrgID = ""
   txtDescAddress.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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


Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sFLAG_CURRENT As String

   Input_InsVarData = False

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If iMode.Mode = Add Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtBudgetYear.Text)) Then
         GoTo BEFORE_EXIT
      End If
   
      If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", Trim$(txtOrderNo.Text)) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If chkFlagCurrent.value = Unchecked Then
      sFLAG_CURRENT = CANCEL_CODE
   Else
      sFLAG_CURRENT = ACTIVE_CODE
   End If
   If Not SASDAddVar(gSaSc, pSASD, "FLAG_CURRENT", Trim$(sFLAG_CURRENT)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   
   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function


Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   'Call Service
   If Not CallService(gSaSc, "E1_InsEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function


Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

UpdateData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_UpdEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Edit Data Complete
   Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

   UpdateData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

DeleteData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function



Private Function GetData(Optional bShowDatanotFound As Boolean = False) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sData2 As String
Dim pCode As String
Dim pdata() As String
Dim pData2() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sFlagCurrent As String
Dim sFlagCurrentTmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim tmpQuantity As String
Dim RowCount As Long
Dim Rowcount2 As Long

Dim cls As clsPipeData
Dim cls2 As clsPipeData

Dim i As Long
Dim j As Long
Dim k As Long
Dim X As Long
Dim lDataSummary() As Long
Dim sTmpRecordType As String
Dim sOldEqGrpname As String
Dim sTmpEqGrpname As String
Dim sTmpEqTypeCode As String
Dim sTmpRentGroupCode As String
Dim sTmpOldEqTypeCode As String
Dim sTmpOldRentGroupCode As String
Dim sTmpCode As String
Dim sTmpEqSetTypeCode As String
Dim sOldRecordType As String
   GetData = False
   mFlagRenderGrid = False
   
   mArray2.Clear
   
   sTmpEqTypeCode = ""
   sTmpRentGroupCode = ""
   sTmpOldEqTypeCode = ""
   sTmpOldRentGroupCode = ""
   sTmpCode = ""
   
   mArray.Clear
   GridEX.enabled = True
   
   pSASD = gSaSc.SASDAlloc

   'input Data
   If mFlagSearch Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", mOrderNo) Then GoTo BEFORE_EXIT
   If mTmpOrgID <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mTmpOrgID) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, "E1_GetEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT


   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")
      
   If pCode = RET_DATA_NOT_FOUND And Not rdbOrg.value Then
      GetData = True
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กรอบอัตรากำลังเครื่องจักรกล") Then
            
      GoTo BEFORE_EXIT
   End If
   
   mEqFrameID = SASDGetValue(gSaSc, rcode, "EQ_FRAME_ID")
   mBudgetYear = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   txtBudgetYear.Text = mBudgetYear
   mOrderNo = SASDGetValue(gSaSc, rcode, "ORDER_NO")
   txtOrderNo.Text = mOrderNo
   mFlagCurrent = SASDGetValue(gSaSc, rcode, "FLAG_CURRENT")
   mCurrentOrderNo = SASDGetValue(gSaSc, rcode, "CURRENT_ORDER_NO")
   If mCurrentOrderNo <> "" Then
      lblFramePattern.Caption = "กรอบอัตรากำลังล่าสุด : ปีงบประมาณ " & mBudgetYear & " ครั้งที่ " & mCurrentOrderNo
   Else
      lblFramePattern.Caption = "กรอบอัตรากำลังล่าสุด : -"
   End If
   
   If mFlagCurrent = ACTIVE_CODE Then
      chkFlagCurrent.value = Checked
   Else
      chkFlagCurrent.value = Unchecked
   End If
   

   ' ********** Get ข้อมูลชุดเครื่องจักรกล (สำหรับแสดงส่วนของ header ในตาราง)**********
   sData2 = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   Rowcount2 = val(sData2)
   If Rowcount2 < 1 Then GoTo BEFORE_EXIT

   Set cls2 = New clsPipeData
   If Not cls2.init(gSaSc, ColumnPipe, Rowcount2, CONST_COL_COUNT_HEADER_COLUMN, rcode) Then GoTo BEFORE_EXIT
   
   Call cls2.SetValue(CONST_EQ_SET_TYPE_CODE, "EQ_CODE")
   Call cls2.SetValue(CONST_EQ_SET_TYPE_NAME, "EQ_NAME")
   
   
   
   ReDim pData2(CONST_COL_COUNT_HEADER_COLUMN) As String

   For i = 1 To Rowcount2
      pData2(CONST_EQ_SET_TYPE_CODE) = cls2.GetValue(CONST_EQ_SET_TYPE_CODE)
      pData2(CONST_EQ_SET_TYPE_NAME) = cls2.GetValue(CONST_EQ_SET_TYPE_NAME)
      mArray2.Add pData2
   Next i


' ********** Get ข้อมูลรายละเอียดอัตรากำลัง**********
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT_2")
   RowCount = val(sData)
   ReDim lDataSummary(RowCount) As Long

   If RowCount = 0 Then
      If (rdbOrg.value And iMode.Mode <> edit) Or bShowDatanotFound Then Call MsgBox(GetMsg(No_Data_Found, "อัตรากำลังเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION)
      mFlagRenderGrid = True
      GetData = True
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, mColumnCount + 1, rcode) Then
      mFlagRenderGrid = True
      GetData = True
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(CONST_D_EQ_TYPE_CODE, "EQ_TYPE_CODE")
   Call cls.SetValue(CONST_D_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(CONST_D_RENT_GROUP_CODE, "RENT_GROUP_CODE")
   Call cls.SetValue(CONST_D_RENT_GROUP_NAME, "RENT_GROUP_NAME")
   Call cls.SetValue(CONST_D_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(CONST_D_QUANTITY, "QUANTITY")
   Call cls.SetValue(CONST_D_EQ_FRAME_GRP_NAME, "EQ_FRAME_GRP_NAME")
   Call cls.SetValue(CONST_D_EQ_FRAME_GRP_ID, "EQ_FRAME_GRP_ID")
   Call cls.SetValue(CONST_D_RECORD_TYPE, "RECORD_TYPE")

   If RowCount < 1 Then GoTo BEFORE_EXIT
   

   ReDim pdata((mColumnCount + Rowcount2) - 1) As String
 
   i = 0
   j = 0
   k = 0
   X = 0
 
   For i = 1 To RowCount
   
   
      
      sTmpEqTypeCode = cls.GetValue(CONST_D_EQ_TYPE_CODE)
      sTmpRentGroupCode = cls.GetValue(CONST_D_RENT_GROUP_CODE)
      sTmpRecordType = cls.GetValue(CONST_D_RECORD_TYPE)
      
      If sTmpRecordType = "1" And sOldRecordType = "2" And k <> mArray2.ItemCount Then
         pdata(CONST_EQ_FRAME_GRP_NAME) = sOldEqGrpname & " ผลรวม": pdata(CONST_RENT_CODE) = ""
         mArray.Add pdata
         ReDim pdata((mColumnCount + Rowcount2) - 1) As String
      End If
      
      pdata(CONST_RECORD_TYPE) = sTmpRecordType
      sOldRecordType = sTmpRecordType
      pdata(CONST_RENT_CODE) = sTmpEqTypeCode & "-" & sTmpRentGroupCode
      pdata(CONST_RENT_GROUP_NAME) = cls.GetValue(CONST_D_RENT_GROUP_NAME)
      pdata(CONST_EQ_FRAME_GRP_NAME) = cls.GetValue(CONST_D_EQ_FRAME_GRP_NAME)
      pdata(CONST_EQ_FRAME_GRP_ID) = cls.GetValue(CONST_D_EQ_FRAME_GRP_ID)
      
      
      If pdata(CONST_EQ_FRAME_GRP_NAME) = sOldEqGrpname Then
         pdata(CONST_EQ_FRAME_GRP_NAME) = ""
         pdata(CONST_SEQ_NUMBER) = ""
      Else
         sOldEqGrpname = pdata(CONST_EQ_FRAME_GRP_NAME)
         pdata(CONST_SEQ_NUMBER) = X + 1
         X = X + 1
      End If
      
      sTmpEqSetTypeCode = cls.GetValue(CONST_D_EQ_SET_TYPE_CODE)
      tmpQuantity = cls.GetValue(CONST_D_QUANTITY)
      
      If sTmpRecordType = "2" Then
         For k = 1 To mArray2.ItemCount
            sTmpCode = mArray2(k, CONST_EQ_SET_TYPE_CODE)
            If sTmpEqSetTypeCode = sTmpCode Then
               pdata(mColumnDefaultCount + (k - 1)) = tmpQuantity + val(pdata(mColumnDefaultCount + (k - 1)))
               lDataSummary(k - 1) = lDataSummary(k - 1) + tmpQuantity
               Exit For
            End If
         Next k
      Else
         k = 0
      End If
      
      If k = mArray2.ItemCount Or (i = RowCount) Then
      
         pdata(CONST_EQ_FRAME_GRP_NAME) = sOldEqGrpname & " ผลรวม": pdata(CONST_RENT_CODE) = ""
         
      End If

      If (i = RowCount Or k = 0 Or k = mArray2.ItemCount) And (sTmpEqTypeCode <> sTmpOldEqTypeCode Or sTmpRentGroupCode <> sTmpOldRentGroupCode) Then
         mArray.Add pdata
         sTmpOldEqTypeCode = sTmpEqTypeCode
         sTmpOldRentGroupCode = sTmpRentGroupCode
         ReDim pdata((mColumnCount + Rowcount2) - 1) As String
      End If
      
      If i = RowCount Then
         ReDim pdata((mColumnCount + Rowcount2) - 1) As String
         pdata(CONST_EQ_FRAME_GRP_NAME) = "ผลรวมทั้งหมด"
         For k = 1 To mArray2.ItemCount
            pdata(mColumnDefaultCount + (k - 1)) = lDataSummary(k - 1)
         Next k
         mArray.Add pdata
      End If
      
   Next i

   mGridEX.Rebind


   
   mFlagRenderGrid = True
   GetData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

   Validate_Data = False
   
   If Trim$(txtBudgetYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrderNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblOrderNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtOrderNo.enabled Then txtOrderNo.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If chkFlagCurrent.value = True Then
      If Trim$(txtOrderNo.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblOrderNo.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtOrderNo.enabled Then txtOrderNo.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If rdbOrg.value = True Then
      If Trim$(MskAddress.Text) = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, rdbOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If MskAddress.enabled Then MskAddress.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function GetColumnHeader() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pdata() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sFlagCurrent As String
Dim sFlagCurrentTmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim RowCount As Long

Dim cls As clsPipeData
Dim i As Long

   GetColumnHeader = False

   mArray2.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", ACTIVE_CODE) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "ORDER_NO", Trim$(txtOrderNo.Text)) Then GoTo BEFORE_EXIT

   'If Not CallService(gSaSc, "E1_LstEquipFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstEquipSetType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT


   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "ชุดเครื่องจักรกล") Then GoTo BEFORE_EXIT


   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")

   RowCount = val(sData)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT_HEADER_COLUMN, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(CONST_EQ_SET_TYPE_NAME, "EQ_SET_TYPE_NAME")

   If RowCount < 1 Then GoTo BEFORE_EXIT


   ReDim mDataHeader(CONST_COL_COUNT_HEADER_COLUMN - 1) As String
   ReDim mDataHeaderCodeArr(RowCount) As String

   mTmpColumnCount = RowCount

   For i = 1 To RowCount

      mDataHeader(CONST_EQ_SET_TYPE_CODE) = cls.GetValue(CONST_EQ_SET_TYPE_CODE)
      mDataHeader(CONST_EQ_SET_TYPE_NAME) = cls.GetValue(CONST_EQ_SET_TYPE_NAME)

      mDataHeaderCodeArr(i) = mDataHeader(CONST_EQ_SET_TYPE_CODE)

      mArray2.Add mDataHeader
   Next i

   GetColumnHeader = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetColumnHeader")
   Err.Raise gErrhandler.LastErrNo, "GetColumnHeader", gErrhandler.LastErrMsg
End Function



Private Sub manageObject(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long

If sMode = Add Then

   txtBudgetYear.enabled = True
   txtOrderNo.enabled = True
   chkFlagCurrent.enabled = True
   
   rdbAll.enabled = False
   rdbOrg.enabled = False
   MskAddress.enabled = False
   cmdFind.enabled = False
   txtDescAddress.enabled = False

ElseIf sMode = edit Then
   txtBudgetYear.enabled = False
   txtOrderNo.enabled = False
   chkFlagCurrent.enabled = True
   
   rdbAll.enabled = False
   rdbOrg.enabled = False
   MskAddress.enabled = False
   cmdFind.enabled = False
   txtDescAddress.enabled = False
   
ElseIf sMode = Initial Then
   txtBudgetYear.enabled = True
   txtOrderNo.enabled = True
   chkFlagCurrent.enabled = True
   
   rdbAll.enabled = True
   rdbOrg.enabled = True
   MskAddress.enabled = True
   cmdFind.enabled = True
   txtDescAddress.enabled = False

Else 'Ready
   txtBudgetYear.enabled = True
   txtOrderNo.enabled = True
   chkFlagCurrent.enabled = True
   
   rdbAll.enabled = True
   rdbOrg.enabled = True
   MskAddress.enabled = True
   cmdFind.enabled = True
   txtDescAddress.enabled = False
   GridEX.enabled = True

End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub


Private Sub manageButton(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = Add Then
   cmdSelect.enabled = False
   cmdEqGrp.Visible = False
   cmdFramePattern.Visible = False
   cmdDetail.Visible = False

   cmdAdd.Visible = True
   cmdAdd.enabled = False
   
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdSearch.Visible = False
   cmdClone.Visible = False
   cmdPrint.Visible = False

   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False
   cmdEqGrp.enabled = False
   cmdFramePattern.enabled = False
   cmdDetail.enabled = False

ElseIf sMode = edit Then
   cmdSelect.enabled = False
   cmdFramePattern.Visible = False
   cmdDetail.Visible = False

   cmdAdd.Visible = False
   cmdEdit.Visible = True
   cmdEdit.enabled = False
   cmdDelete.Visible = False
   cmdSearch.Visible = False
   cmdClone.Visible = False
   cmdPrint.Visible = False

   cmdSave.Visible = True
   cmdCancel.Visible = True
   cmdExit.Visible = False
   
   cmdFramePattern.Visible = True
   cmdDetail.Visible = True
   cmdEqGrp.enabled = True
   cmdFramePattern.enabled = True
   cmdDetail.enabled = True
   
ElseIf sMode = Initial Then
   
   Call SetMode(Me, sMode)
   cmdEqGrp.Visible = False
   cmdFramePattern.Visible = False
   cmdDetail.Visible = False
   txtBudgetYear.Locked = False
   txtOrderNo.Locked = False
   cmdSelect.enabled = cBoolTag(cmdSearch.tag)
Else 'Ready
   cmdSelect.enabled = cBoolTag(cmdSearch.tag)
   cmdEqGrp.Visible = True
   cmdFramePattern.Visible = True
   cmdDetail.Visible = True

   cmdAdd.Visible = True
   cmdAdd.enabled = cBoolTag(cmdAdd.tag)
   cmdEdit.Visible = True
   cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   cmdDelete.Visible = True
   cmdSearch.Visible = True
   cmdClone.Visible = True
   cmdPrint.Visible = True

   cmdSave.Visible = False
   cmdCancel.Visible = False
   cmdExit.Visible = True
   
   cmdFramePattern.Visible = True
   cmdDetail.Visible = True
   cmdEqGrp.enabled = False
   cmdFramePattern.enabled = False
   cmdDetail.enabled = False
End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButton")
   Err.Raise gErrhandler.LastErrNo, "manageButton", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField_NonClear_Header()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) And obj.Name <> txtBudgetYear.Name And obj.Name <> txtOrderNo.Name Then
           obj.Text = ""
       End If
       If (TypeOf obj Is OptionButton) Then
           obj.value = False
       End If
       If (TypeOf obj Is MaskEdBox) Then
           obj.Text = ClearMskEd(obj)
       End If
   Next obj
   mBudgetYear = ""
   mCurrentOrderNo = ""
   lblFramePattern.Caption = "กรอบอัตรากำลังล่าสุด : -"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   txtBudgetYear.Text = ""
   txtOrderNo.Text = ""
   Call ClearField_NonClear_Header
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub rdbAll_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If rdbAll.value = True Then
      rdbOrg.value = False
      mTmpOrgID = ""
      MskAddress.Text = gConstOrgFormat
      txtDescAddress.Text = ""
      MskAddress.enabled = False
      cmdFind.enabled = False
      rdbOrg.ForeColor = &H80000012
      
      Call ClearGrid
      iMode.Mode = Initial
   
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
      MskAddress.enabled = False
      cmdFind.enabled = False
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtBudgetYear.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "rdbOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub rdbOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If rdbOrg.value = True Then
      rdbAll.value = False
      MskAddress.enabled = True
      cmdFind.enabled = True
      rdbOrg.ForeColor = &HC00000
      MskAddress.Text = gConstOrgAddressFormat
      Call ClearGrid
      iMode.Mode = Initial
   
      Call manageObject(iMode.Mode)
      Call manageButton(iMode.Mode)
      If iMode.Mode = Ready Or iMode.Mode = Initial Then
         MskAddress.enabled = True
         cmdFind.enabled = True
      End If
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   MskAddress.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "rdbOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub








Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode.Mode <> Ready Then GoTo BEFORE_EXIT
   
   If mbCheckCurrentChange = False Then
      chkFlagCurrent.value = ChkCurrentOrderNo
   End If
   
   Call ClearGrid
   iMode.Mode = Initial

   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      
      If Trim$(txtBudgetYear.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblBudgetYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      ElseIf Trim$(txtOrderNo.Text) = "" Then
         mLock.UnlockUI: If txtOrderNo.enabled Then txtOrderNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not CheckKeyDown_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
      Call LoadData(True)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrderNo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode.Mode <> Ready Then GoTo BEFORE_EXIT
   If mbCheckCurrentChange = False Then
      chkFlagCurrent.value = ChkCurrentOrderNo
   End If
   
   Call ClearGrid
   iMode.Mode = Initial

   Call manageObject(iMode.Mode)
   Call manageButton(iMode.Mode)
   
   
        
BEFORE_EXIT:
   mbCheckCurrentChange = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrderNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrderNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim FlagTmp1 As Boolean
   If iMode.Mode = Add Or iMode.Mode = edit Then GoTo BEFORE_EXIT
   mFlagCheckSetFocus = False
   FlagTmp1 = False
   
   If KeyCode = 13 Then
      
      If Trim$(txtBudgetYear.Text) = "" Then
         mLock.UnlockUI: If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
         GoTo BEFORE_EXIT
      ElseIf Trim$(txtOrderNo.Text) = "" Then
         mLock.UnlockUI: If txtOrderNo.enabled Then txtOrderNo.SetFocus
         GoTo BEFORE_EXIT
      End If
      If Not CheckKeyDown_Permission(cmdSearch.tag, KeyCode) Then GoTo BEFORE_EXIT
      Call LoadData(True)
   End If
   
        
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrderNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
