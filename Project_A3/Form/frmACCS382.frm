VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS382 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   6
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   5
      Top             =   6690
      Width           =   1305
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   4
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   11775
      Begin VB.ComboBox cboService_Option 
         Height          =   315
         Left            =   2430
         TabIndex        =   1
         Top             =   300
         Width           =   2325
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1545
         Left            =   120
         TabIndex        =   17
         Top             =   4500
         Width           =   11415
         Begin VB.CheckBox chkAll 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปรับปรุงทุกหน่วยงาน"
            Enabled         =   0   'False
            Height          =   345
            Left            =   7830
            TabIndex        =   28
            Top             =   960
            Width           =   1935
         End
         Begin VB.CheckBox chkCenter 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ส่วนกลาง"
            Enabled         =   0   'False
            Height          =   345
            Left            =   7830
            TabIndex        =   25
            Top             =   225
            Width           =   1245
         End
         Begin EMS.SmartTextBox txtAdvTotalAmt 
            Height          =   315
            Left            =   2280
            TabIndex        =   2
            Top             =   600
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   1
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtAdvCashAmt 
            Height          =   315
            Left            =   2280
            TabIndex        =   3
            Top             =   990
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   1
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3045
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   225
            Width           =   4050
            _ExtentX        =   7144
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   2280
            TabIndex        =   24
            Top             =   225
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtBankAdvAmt 
            Height          =   315
            Left            =   6210
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   990
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   1
            BackColor       =   14737632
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
         Begin VB.Label lblBankAdvAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วงเงินคงเหลือในธนาคารพาณิชย์"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   3780
            TabIndex        =   26
            Top             =   1035
            Width           =   2355
         End
         Begin VB.Label lblOrgCode 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   750
            TabIndex        =   20
            Top             =   255
            Width           =   1455
         End
         Begin VB.Label lblAdvTotalAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วงเงินทดรองจ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   750
            TabIndex        =   19
            Top             =   645
            Width           =   1455
         End
         Begin VB.Label lblAdvCashAmt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "วงเงินที่เป็นเงินสด"
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   750
            TabIndex        =   18
            Top             =   1035
            Width           =   1455
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   8
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtCreate_User 
            Height          =   315
            Left            =   600
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtCreate_Datetime 
            Height          =   315
            Left            =   3360
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdate_User 
            Height          =   315
            Left            =   6300
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox txtUpdate_Datetime 
            Height          =   315
            Left            =   9300
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
         Begin VB.Label lblCreate_User 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   16
            Top             =   180
            Width           =   555
         End
         Begin VB.Label lblCreate_Datetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   15
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblUpdate_Datetime 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   14
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblUpdate_User 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   13
            Top             =   180
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3675
         Left            =   120
         TabIndex        =   21
         Top             =   810
         Width           =   11400
         _ExtentX        =   20108
         _ExtentY        =   6482
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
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
         FormatStyle(1)  =   "frmACCS382.frx":0000
         FormatStyle(2)  =   "frmACCS382.frx":015C
         FormatStyle(3)  =   "frmACCS382.frx":020C
         FormatStyle(4)  =   "frmACCS382.frx":02C0
         FormatStyle(5)  =   "frmACCS382.frx":0398
         FormatStyle(6)  =   "frmACCS382.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS382.frx":0530
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูลตาม "
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   810
         TabIndex        =   22
         Top             =   360
         Width           =   1545
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   0
      Top             =   6690
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS382"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS382"
Private Const SCREEN_ID = "ACCS382"
Private Const TITLE_NAME = "วงเงินทดรองจ่ายของหน่วยงาน"
Private iMode As Enum_ScrMode
Private CountAct As Long
'GRID1
Private sUser_ID As String
Private sUSER_NAME As String
Private sORG_ID As String
Private sORG_NAME As String
Private DataArray As CgrdArray
Private RecordCount As Double
Private highlight As Long
Private tempOrgID As String

Private Enum COL
   CODE_ORG
   ORG_NAME
   ORG_CENTER
   ADVANCE_TOTAL_AMT
   ADVANCE_CASH_AMT
   ADVANCE_BANK_AMT
   ORG_ID
   Create_User
   create_datetime
   ADV_UPDATE_USER
   ADV_UPDATE_DATETIME
   DATA_FLAG
   count
End Enum

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean


Private Sub cboSevice_option_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
      mCArray.Clear
      mCGridEX.Rebind
   
   If Not LoadData() Then
      mCArray.Clear
      mCGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
      
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSevice_option_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cboService_option_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
'   If Not ValidateData Then GoTo BEFORE_EXIT
      mCArray.Clear
      mCGridEX.Rebind
      Call ClearField
   If Not LoadData Then
      mCArray.Clear
      mCGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
      
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSevice_option_Click")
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
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
      cmdEdit.SetFocus
   Else
      iMode = Ready
      Call SetFocusGrid
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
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
Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetControl(True)
   Call SetMode(Me, iMode)
   highlight = grdData.row
   mLock.UnlockUI: If txtAdvTotalAmt.Enabled Then txtAdvTotalAmt.SetFocus


   mLock.UnlockUI
   If txtAdvTotalAmt.Enabled Then txtAdvTotalAmt.SetFocus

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

Private Sub cmdSave_Click()

On Error GoTo ErrHandle
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not EditData Then GoTo BEFORE_EXIT
   
   If chkAll.value = Checked Then
      Call LoadData
   Else
      mCArray(grdData.row, COL.ADVANCE_TOTAL_AMT) = txtAdvTotalAmt.Text
      mCArray(grdData.row, COL.ADVANCE_CASH_AMT) = txtAdvCashAmt.Text
      mCArray(grdData.row, COL.ADVANCE_BANK_AMT) = Format_Money(ToDbl(txtAdvTotalAmt.Text) - ToDbl(txtAdvCashAmt.Text))
      mCArray(grdData.row, COL.ADV_UPDATE_USER) = gUser.UserName
      mCArray(grdData.row, COL.ADV_UPDATE_DATETIME) = gCurrentDateTime
      Call SumData(False)
      mCGridEX.Rebind
      
   End If
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   grdData.row = highlight
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)

   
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
Private Sub cboService_Option_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
      mCArray.Clear
      mCGridEX.Rebind

   If Not LoadData Then
      
      mCArray.Clear
      mCGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
      
  
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSevice_option_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long: Dim rcode As Long: Dim sData As String
Dim rowCount As Long
Dim pMsgDetail  As String: Dim pMsg As String: Dim pCode As String
Dim cls As clsPipeData

   EditData = False

   If Not ValidateData Then GoTo BEFORE_EXIT
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "USER_ID", gUser.UserID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADVANCE_TOTAL_AMT", UnFormat_Number(txtAdvTotalAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ADVANCE_CASH_AMT", UnFormat_Number(txtAdvCashAmt.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FUND_FLAG", "Y") Then GoTo BEFORE_EXIT
   If chkAll.value = Checked Then
      If Not SASDAddVar(gSaSc, pSASD, "UPDATE_ALL", "Y") Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "ORG_UpdAdvanceMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   tempOrgID = Trim$(mCArray(grdData.row, COL.ORG_ID))
   
   EditData = True
   If EditData Then
      Call GetResMsg(0, GetMsg(Edit_Data_Ready, "", ""), , vbInformation, MSG_TITLE_INFORMATION)
      mLock.UnlockUI
   End If
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   
   If Trim$(txtAdvTotalAmt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAdvTotalAmt.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAdvTotalAmt.Visible And txtAdvTotalAmt.Enabled Then txtAdvTotalAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtAdvCashAmt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblAdvCashAmt.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAdvCashAmt.Visible And txtAdvCashAmt.Enabled Then txtAdvCashAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If CDbl(Trim$(txtAdvTotalAmt.Text)) < CDbl(Trim$(txtAdvCashAmt.Text)) Then
      Call GetResMsg(0, GetMsg(edit_Data_Fail, "วงเงินที่เป็นเงินสดเกินวงเงินทดรองจ่าย", ""), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAdvCashAmt.Visible And txtAdvCashAmt.Enabled Then txtAdvCashAmt.SetFocus
      GoTo BEFORE_EXIT
   End If
      
      
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is ComboBox Then
         obj.Enabled = Not pFlag
      End If
   Next
   
   chkAll.Enabled = pFlag And (gUser.ORG_CENTER = "Y")
   chkAll.value = Unchecked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call SetFocusGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Me.tag = SCREEN_ID

   cmdEdit.tag = "EDIT"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadComboData
   Call LoadData
   
      If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   Call SetMode(Me, iMode)
   Call SetControl(False)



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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub
Private Function LoadComboData() As Boolean
On Error GoTo ErrHandle

   LoadComboData = False
   
   cboService_Option.AddItem ("รหัสหน่วยงาน")
   cboService_Option.AddItem ("ชื่อหน่วยงาน")
   cboService_Option.AddItem ("ส่วนกลาง/ภูมิภาค")
   cboService_Option.AddItem ("วงเงินทดรองจ่าย")
   cboService_Option.listindex = 0
   
   LoadComboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Function
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
Dim fmtCon As JSFmtCondition

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 1095, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 2955, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส่วนกลาง/ภูมิภาค", 1395, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินทดรองจ่าย", 1410, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินที่เป็นเงินสด", 1530, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินคงเหลือในธนาคารพาณิชย์", 2355, jgexAlignRight)

   m_TotalWidth = 10740
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   Set fmtCon = grdData.FmtConditions.Add(COL.ORG_NAME + 1, jgexEqual, "รวม")
   fmtCon.FormatStyle.BackColor = &HC0FFFF
   fmtCon.FormatStyle.FontBold = True

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sflag As String
Dim sOption As String


   LoadData = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If cboService_Option.Text = "รหัสหน่วยงาน" Then
      sOption = "C"
   ElseIf cboService_Option.Text = "ชื่อหน่วยงาน" Then
      sOption = "N"
   ElseIf cboService_Option.Text = "ส่วนกลาง/ภูมิภาค" Then
      sOption = "O"
   ElseIf cboService_Option.Text = "วงเงินทดรองจ่าย" Then
      sOption = "A"
   End If
   

   If Not SASDAddVar(gSaSc, pSASD, "USER_ID", gUser.UserID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If gUser.ORG_CENTER = "N" Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_FUND_FLAG", "Y") Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", sOption) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "ORG_LstAdvanceMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.Init(gSaSc, RowPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   RecordCount = rowCount
   
   For i = 0 To rowCount - 1
      Call cls.SetValue(i, "RECORD")
      ReDim pData(COL.count) As String
      
      pData(COL.ORG_ID) = SASDGetValue(gSaSc, rcode, "ORG_ID[" & i & "]")
      If SASDGetValue(gSaSc, rcode, "ORG_CENTER[" & i & "]") = "Y" Then
         pData(COL.ORG_CENTER) = "ส่วนกลาง"
        Else
         pData(COL.ORG_CENTER) = "ภูมิภาค"
      End If
      pData(COL.CODE_ORG) = SASDGetValue(gSaSc, rcode, "ORG_CODE[" & i & "]") & "-" & SASDGetValue(gSaSc, rcode, "ORG_SUBCODE[" & i & "]")
      pData(COL.ORG_NAME) = SASDGetValue(gSaSc, rcode, "ORG_NAME[" & i & "]")
      pData(COL.Create_User) = SASDGetValue(gSaSc, rcode, "CREATE_USER[" & i & "]")
      pData(COL.create_datetime) = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME[" & i & "]")
      pData(COL.ADVANCE_TOTAL_AMT) = Format_Number(SASDGetValue(gSaSc, rcode, "ADVANCE_TOTAL_AMT[" & i & "]"))
      pData(COL.ADVANCE_CASH_AMT) = Format_Number(SASDGetValue(gSaSc, rcode, "ADVANCE_CASH_AMT[" & i & "]"))
      pData(COL.ADVANCE_BANK_AMT) = Format_Number(ToDbl(pData(COL.ADVANCE_TOTAL_AMT)) - ToDbl(pData(COL.ADVANCE_CASH_AMT)))
      pData(COL.ADV_UPDATE_USER) = SASDGetValue(gSaSc, rcode, "ADV_UPDATE_USER[" & i & "]")
      pData(COL.ADV_UPDATE_DATETIME) = SASDGetValue(gSaSc, rcode, "ADV_UPDATE_DATETIME[" & i & "]")
      pData(COL.DATA_FLAG) = FLAG_Y
           
      mCArray.Add pData
   Next i
   If gUser.ORG_CENTER = "Y" Then
      Call SumData(True)
   End If

     
   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SumData(pCreateNewRow As Boolean)
On Error GoTo ErrHandle
Dim pData() As String
Dim advanceAmt As Double
Dim cashAmt As Double
Dim last As Integer
Dim i As Integer
   
   advanceAmt = 0
   cashAmt = 0
   For i = 1 To mCArray.ItemCount
      advanceAmt = advanceAmt + ToDbl(mCArray(i, COL.ADVANCE_TOTAL_AMT))
      cashAmt = cashAmt + ToDbl(mCArray(i, COL.ADVANCE_CASH_AMT))
   Next i
   If pCreateNewRow Then
      ReDim pData(COL.count) As String
      pData(COL.ORG_NAME) = "รวม"
      pData(COL.ADVANCE_TOTAL_AMT) = Format_Number(advanceAmt)
      pData(COL.ADVANCE_CASH_AMT) = Format_Number(cashAmt)
      pData(COL.ADVANCE_BANK_AMT) = Format_Number(advanceAmt - cashAmt)
      pData(COL.DATA_FLAG) = FLAG_N
      Call mCArray.Add(pData)
   Else
      last = mCArray.ItemCount
      mCArray(last, COL.ADVANCE_TOTAL_AMT) = Format_Number(advanceAmt)
      mCArray(last, COL.ADVANCE_CASH_AMT) = Format_Number(cashAmt)
      mCArray(last, COL.ADVANCE_BANK_AMT) = Format_Number(advanceAmt - cashAmt)
   End If
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SumData")
   Err.Raise gErrhandler.LastErrNo, "SumData", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   If mCArray(grdData.row, COL.DATA_FLAG) = FLAG_Y Then
      cmdEdit.Enabled = True
      i = grdData.row
      
      If mCArray(grdData.row, COL.ORG_CENTER) = "ส่วนกลาง" Then
         chkCenter.value = Checked
        Else
         chkCenter.value = Unchecked
      End If
      sORG_ID = mCArray(grdData.row, COL.ORG_ID)
      sORG_NAME = mCArray(grdData.row, COL.ORG_NAME)
      mskOrg.Text = mCArray(grdData.row, COL.CODE_ORG)
      txtOrgName.Text = sORG_NAME
      txtAdvTotalAmt.Text = mCArray(grdData.row, COL.ADVANCE_TOTAL_AMT)
      txtAdvCashAmt.Text = mCArray(grdData.row, COL.ADVANCE_CASH_AMT)
      txtBankAdvAmt.Text = mCArray(grdData.row, COL.ADVANCE_BANK_AMT)
      txtCreate_User.Text = mCArray(grdData.row, COL.Create_User)
      txtCreate_Datetime.Text = ThaiDate(mCArray(grdData.row, COL.create_datetime))
      txtUpdate_User.Text = mCArray(grdData.row, COL.ADV_UPDATE_USER)
      txtUpdate_Datetime.Text = ThaiDate(mCArray(grdData.row, COL.ADV_UPDATE_DATETIME))
   Else
      cmdEdit.Enabled = False
      i = grdData.row
      chkCenter.value = Unchecked
      sORG_ID = ""
      sORG_NAME = ""
      mskOrg.Text = ""
      txtOrgName.Text = ""
      txtAdvTotalAmt.Text = ""
      txtAdvCashAmt.Text = ""
      txtBankAdvAmt.Text = ""
      txtCreate_User.Text = ""
      txtCreate_Datetime.Text = ""
      txtUpdate_User.Text = ""
      txtUpdate_Datetime.Text = ""
   End If
   


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS380 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      chkCenter.value = False
   Next
   mskOrg.Text = gConstOrgFormat
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg

End Sub

Private Sub txtAdvCashAmt_Change()
   CalMoney
End Sub

Private Sub txtAdvCashAmt_KeyDown(KeyCode As Integer, Shift As Integer)
   CalMoney
End Sub

Private Sub CalMoney()
On Error GoTo ErrHandle
   txtBankAdvAmt.Text = Format_Number(ToDbl(txtAdvTotalAmt.Text) - ToDbl(txtAdvCashAmt.Text))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalMoney")
   Err.Raise gErrhandler.LastErrNo, "CalMoney", gErrhandler.LastErrMsg
End Sub

Private Sub txtAdvTotalAmt_Change()
   CalMoney
End Sub

Private Sub txtAdvTotalAmt_KeyPress(KeyAscii As Integer)
   CalMoney
End Sub
