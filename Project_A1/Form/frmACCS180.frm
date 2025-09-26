VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS180 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   -225
   ClientTop       =   1590
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCopyExp 
      Caption         =   "คัดลอก"
      Height          =   375
      Left            =   4140
      TabIndex        =   37
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   33
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   4
      Top             =   -90
      Width           =   11715
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   1230
         TabIndex        =   28
         Top             =   210
         Width           =   975
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   2145
         Left            =   90
         TabIndex        =   16
         Top             =   4020
         Width           =   11535
         Begin VB.CheckBox chkTransOut 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถัวจ่ายออก ส่วนกลางต้องอนุมัติ"
            Height          =   255
            Left            =   4380
            TabIndex        =   44
            Top             =   960
            Value           =   1  'Checked
            Width           =   2535
         End
         Begin VB.CheckBox chkTransIn 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถัวจ่ายเข้า ส่วนกลางต้องอนุมัติ"
            Height          =   255
            Left            =   6990
            TabIndex        =   43
            Top             =   960
            Value           =   1  'Checked
            Width           =   2415
         End
         Begin EMS.ComboSelect cboExpType 
            Height          =   315
            Left            =   1800
            TabIndex        =   41
            Top             =   180
            Width           =   3645
            _ExtentX        =   6429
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
         Begin VB.CheckBox chkBranchBudget 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ข้อมูลโอนขายบิล"
            Height          =   255
            Left            =   4380
            TabIndex        =   38
            Top             =   585
            Value           =   1  'Checked
            Width           =   1425
         End
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   30
            Top             =   240
            Width           =   1560
         End
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   225
            Left            =   1800
            TabIndex        =   27
            Top             =   1740
            Value           =   1  'Checked
            Width           =   1065
         End
         Begin VB.ComboBox cboType 
            Height          =   315
            Left            =   1800
            Style           =   2  'Dropdown List
            TabIndex        =   18
            Top             =   555
            Width           =   1575
         End
         Begin VB.CheckBox chkFromMis 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ข้อมูลวัสดุเครื่องจักรกล"
            Height          =   255
            Left            =   6990
            TabIndex        =   17
            Top             =   585
            Value           =   1  'Checked
            Width           =   2055
         End
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   19
            Top             =   930
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtNickName 
            Height          =   315
            Left            =   4380
            TabIndex        =   20
            Top             =   1680
            Width           =   4965
            _ExtentX        =   8758
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1800
            TabIndex        =   21
            Top             =   1320
            Width           =   7545
            _ExtentX        =   13309
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   100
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
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   32
            Top             =   1200
            Width           =   1560
         End
         Begin VB.CommandButton cmdCancelList 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   36
            Top             =   1200
            Width           =   1560
         End
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   31
            Top             =   720
            Width           =   1560
         End
         Begin EMS.SmartTextBox txtNo 
            Height          =   315
            Left            =   3630
            TabIndex        =   39
            Top             =   930
            Width           =   615
            _ExtentX        =   1085
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   35
            Top             =   720
            Width           =   1560
         End
         Begin VB.Label lblExpType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทค่าใช้จ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   465
            TabIndex        =   42
            Top             =   240
            Width           =   1200
         End
         Begin VB.Label lblNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ลำดับที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3060
            TabIndex        =   40
            Top             =   990
            Width           =   480
         End
         Begin VB.Label lblType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "งบ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1485
            TabIndex        =   26
            Top             =   615
            Width           =   180
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   1230
            TabIndex        =   25
            Top             =   1725
            Width           =   465
         End
         Begin VB.Label lblCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสรายการค่าใช้จ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   24
            Top             =   990
            Width           =   1470
         End
         Begin VB.Label lblNickName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อ (แบบย่อ)  "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3420
            TabIndex        =   23
            Top             =   1725
            Width           =   945
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อรายการค่าใช้จ่าย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   22
            Top             =   1365
            Width           =   1380
         End
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   5
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   13
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   12
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   11
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   10
            Top             =   60
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3390
         Left            =   90
         TabIndex        =   14
         Top             =   630
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   5980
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS180.frx":0000
         FormatStyle(2)  =   "frmACCS180.frx":015C
         FormatStyle(3)  =   "frmACCS180.frx":020C
         FormatStyle(4)  =   "frmACCS180.frx":02C0
         FormatStyle(5)  =   "frmACCS180.frx":0398
         FormatStyle(6)  =   "frmACCS180.frx":0450
         FormatStyle(7)  =   "frmACCS180.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS180.frx":0550
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   255
         TabIndex        =   29
         Top             =   225
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   3
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   2
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAccountDetail 
      Caption         =   "รายละเอียดรหัสบัญชี"
      Height          =   375
      Left            =   5520
      TabIndex        =   1
      Top             =   6740
      Width           =   2055
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   34
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS180"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS180"
Private Const SCREEN_ID = "ACCS180"
Private Const TITLE_NAME = "ข้อมูลรายการค่าใช้จ่าย (เงินโอนขายบิล)"

Private Const YES_STATUS = "ใช่"
Private Const NO_STATUS = "ไม่ใช่"

Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mChangeGroupId As Boolean

Private Enum COL
   C_BUDGET_TYPE = 0
   C_ORDER_NO
   C_EXP_GROUP_NAME
   C_EXP_CODE
   C_EXP_NAME
   C_STATUS
   C_BRANCH_BUDGET_FLAG
   C_FROM_MIS_FLAG
   C_TRANS_OUT
   C_TRANS_IN
   C_USE_FLAG
   C_BRANCH_USE_FLAG
   C_EXP_ID
   C_BUDGET_YEAR
   C_EXP_GROUP_ID
   C_GROUP_ORDER_NO
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_EXP_NAME_ABBR
   C_COUNT
End Enum

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      GoTo BEFORE_EXIT
   End If
   iModeList = Initial
   iMode = Initial
   Call ClearField
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If Len(Trim$(cboBudgetYear.text)) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      iMode = Initial
      
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
      
BEFORE_EXIT:
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeList = Initial
   If Not LoadData Then
      iMode = Initial
      Call LoadCboData
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = vbKeyBack Then
      GoTo BEFORE_EXIT
   End If
         
   If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Then
      KeyAscii = 0
   End If
      
   If Len(cboBudgetYear.text) >= 4 Then
      If cboBudgetYear.SelLength = 0 Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboExpType_Click()
On Error GoTo ErrHandle
   
   Dim lngDefaultOrderNo As Long
   
   If iMode <> Add And iMode <> Edit Then
      GoTo BEFORE_EXIT
   End If
   
   If cboExpType.text = "" Then
      cboType.listindex = -1
      txtNo.text = ""
   Else
      Call CountOrderNo(cboExpType.Text2, lngDefaultOrderNo)
      txtNo.text = str(lngDefaultOrderNo + 1)
      
      Select Case cboExpType.ValueStr
         Case CONST_BUDGET_TYPE_P
            cboType.listindex = 0
         Case CONST_BUDGET_TYPE_O
            cboType.listindex = 1
         Case CONST_BUDGET_TYPE_I
            cboType.listindex = 2
         Case CONST_BUDGET_TYPE_H
            cboType.listindex = 3
         Case CONST_BUDGET_TYPE_E
            cboType.listindex = 4
      End Select
      
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboExpType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAccountDetail_Click()
On Error GoTo ErrHandle
   Dim frm As frmACCS180_1
   
   If Not CheckAccountMapping Then
      'แสดงข้อความกรณีที่ยังไม่ได้ทำ Mapping รหัสบัญชี ประจำปีนั้นๆ
      MsgBox GetMsg(No_Data_Found, "ผังบัญชีประจำปี " & cboBudgetYear.text & vbNewLine & "ต้องทำการจัดทำผังบัญชีประจำปี " & cboBudgetYear.text & " ก่อน"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmACCS180_1
   frm.P_EXP_ID = mCArray(grdData.row, COL.C_EXP_ID)
   frm.P_BUDGET_YEAR = cboBudgetYear.text
   Call Openform_Child(frm, frmMain.hWnd, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccountDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   Call LoadCboData
   iMode = Add
   iModeList = Ready
   Call ClearField
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   txtCode.Locked = False
   txtNickName.Locked = False
   txtName.Locked = False
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.text = val(cboBudgetYear.List(0)) + 1
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
   If cboExpType.Visible And cboExpType.Enabled Then
      cboExpType.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   iModeList = Add
   
   Call ClearField
   cboType.Enabled = False
   chkFromMis.Enabled = True
   txtCode.Locked = False
   txtNickName.Locked = False
   txtName.Locked = False
   
   Call SetListMode(iModeList)
   
   If cboExpType.Visible And cboExpType.Enabled Then
      cboExpType.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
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

   If iMode = Add Then
      Call ClearField
      cboBudgetYear.text = ""
      If grdData.RowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      iMode = Initial
      iModeList = Initial
   ElseIf iMode = Edit Then
      If Not LoadData Then
         iMode = Initial
         iModeList = Initial
      Else
         iMode = Ready
         iModeList = Initial
      End If
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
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

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   If grdData.RowCount > 0 Then
      Call SetFocusGrid
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
      If grdData.Enabled Then grdData.SetFocus
   Else
      Call ClearField
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
      If cmdAddList.Enabled Then cmdAddList.SetFocus
   End If
   
   iModeList = Ready

   Call SetListMode(iModeList)
   Call SetFocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function InsLastExpense() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sServiceName As String

Dim sMaxBudgetYear As String

InsLastExpense = False

   sServiceName = "A1_InsLastExpense"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(cboBudgetYear.text)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, sServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   sMaxBudgetYear = SASDGetValue(gSaSc, rcode, "MAX_BUDGET_YEAR")

InsLastExpense = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsLastExpense")
   Err.Raise gErrhandler.LastErrNo, "InsLastExpense", gErrhandler.LastErrMsg
End Function

Private Sub cmdCopyExp_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox("ต้องการคัดลอกข้อมูล " & TITLE_NAME & _
             " ปีงบประมาณ " & cboBudgetYear.text & _
             " ใช่หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT
   
   iMode = Initial
   iModeList = Initial
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

   If Not InsLastExpense Then GoTo BEFORE_EXIT
   If Not LoadCboData Then GoTo BEFORE_EXIT
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.listindex = 0
   Else
      cboBudgetYear.listindex = -1
   End If
   
   If Not LoadData Then GoTo BEFORE_EXIT
   
   iMode = Ready
   iModeList = Initial
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopyExp_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim tmpYear As String
Dim tmpRow As Integer
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = "รายการค่าใช้จ่าย (เงินโอนขายบิล) "
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then
            tmpYear = cboBudgetYear.text
            tmpRow = grdData.row
          Call LoadCboData
          If cboBudgetYear.ListCount > 0 Then
            cboBudgetYear.text = tmpYear
          End If
          If tmpYear <> "" Then
               Call LoadData
               If tmpRow > -1 Then
                  grdData.row = tmpRow
               End If
          End If
          GoTo BEFORE_EXIT
   End If
Call ClearField
   If grdData.RowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call LoadCboData
   
   iMode = Initial
   iModeList = Initial
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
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

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle
   Dim sOrderNo As String
   Dim sGroupId As String
   Dim sCode As String
   Dim resGroup As String
   Dim resCode As String
   Dim resOrder As String
   Dim sDetail As String
   sDetail = "รายละเอียดรายการค่าใช้จ่าย (เงินโอนขายบิล) ในปีงบประมาณ " & cboBudgetYear.text & " "
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
 
   sOrderNo = Trim$(txtNo.text)
   sGroupId = cboExpType.Text2
   sCode = ClearNewLine(txtCode.text)
    Call findLastColRemove(mCArray, sGroupId, sCode, sOrderNo, resCode, resOrder, resGroup)
   mCArray.Remove (grdData.row)
  
   Call QueryOrderNo(mCArray, resGroup, resOrder, resCode)
   mCGridEX.Rebind
   
   
   If grdData.RowCount > 0 Then
      Call SetFocusGrid
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
   Else
      Call ClearField
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = Edit
   iModeList = Ready
      
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   Call SetFocusGrid
   
   If grdData.Enabled Then grdData.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   Dim sFindRow As String
   Dim sOrderNo As String
   Dim sGroupId As String
   Dim sCode As String
   
   sFindRow = Trim$(txtCode.text)
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case cboType.listindex
      Case 0
         mCArray(grdData.row, COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
      Case 1
         mCArray(grdData.row, COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
      Case 2
         mCArray(grdData.row, COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
      Case 3
         mCArray(grdData.row, COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
      Case 4
         mCArray(grdData.row, COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
   End Select
   
   If chkFromMis.value Then
      mCArray(grdData.row, COL.C_FROM_MIS_FLAG) = YES_STATUS
   Else
      mCArray(grdData.row, COL.C_FROM_MIS_FLAG) = NO_STATUS
   End If
   
   If chkBranchBudget.value Then
      mCArray(grdData.row, COL.C_BRANCH_BUDGET_FLAG) = YES_STATUS
   Else
      mCArray(grdData.row, COL.C_BRANCH_BUDGET_FLAG) = NO_STATUS
   End If
   
    If chkTransOut.value Then
      mCArray(grdData.row, COL.C_TRANS_OUT) = YES_STATUS
   Else
      mCArray(grdData.row, COL.C_TRANS_OUT) = NO_STATUS
   End If
   
   If chkTransIn.value Then
      mCArray(grdData.row, COL.C_TRANS_IN) = YES_STATUS
   Else
      mCArray(grdData.row, COL.C_TRANS_IN) = NO_STATUS
   End If
   
   sCode = ClearNewLine(txtCode.text)
   mCArray(grdData.row, COL.C_EXP_CODE) = sCode
   mCArray(grdData.row, COL.C_EXP_NAME_ABBR) = ClearNewLine(txtNickName.text)
   mCArray(grdData.row, COL.C_EXP_NAME) = ClearNewLine(txtName.text)
   sOrderNo = Trim$(txtNo.text)
   
   mCArray(grdData.row, COL.C_ORDER_NO) = sOrderNo
   sGroupId = cboExpType.Text2
   mChangeGroupId = False
   
   If mCArray(grdData.row, COL.C_EXP_GROUP_ID) <> sGroupId Then
      mChangeGroupId = True
   End If
   
   mCArray(grdData.row, COL.C_EXP_GROUP_ID) = sGroupId
   mCArray(grdData.row, COL.C_EXP_GROUP_NAME) = cboExpType.text
   
   If chkStatus.value Then
      mCArray(grdData.row, COL.C_STATUS) = ACTIVE_NAME
   Else
      mCArray(grdData.row, COL.C_STATUS) = CANCEL_NAME
   End If
   
   Call QueryOrderNo(mCArray, sGroupId, sOrderNo, sCode)
   
   mCGridEX.Rebind
   grdData.row = mCArray.FindPattern(COL.C_EXP_CODE, sFindRow)
'   Call mCGridEX.RefreshRowIndex(grdData.row)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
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
   'Refresh combo before Save
   
   If iMode = Add Then
'         Call LoadCboData
         If cboBudgetYear.ListCount > 0 Then
            cboBudgetYear.text = val(cboBudgetYear.List(0)) + 1
         Else
            If Trim$(cboBudgetYear.text) = "" Then
               Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
               Exit Sub
            End If
         End If
   End If
   'end
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim str As String
   
   str = cboBudgetYear.text
   
   If Not grdData.RowCount > 0 Then
      MsgBox GetMsg(Require_Data_InGrid, "รายการค่าใช้จ่าย"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cmdAddList.Visible And cmdAddList.Enabled Then
         cmdAddList.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   Call LoadCboData
   cboBudgetYear.text = str
   Call LoadData
   iMode = Ready
   iModeList = Initial
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
         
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

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle

   Dim pData(COL.C_COUNT) As String
   Dim str As String
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   str = Trim$(txtCode.text)
   
   Select Case cboType.listindex
      Case 0
         pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
      Case 1
         pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
      Case 2
         pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
      Case 3
         pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
      Case 4
         pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
   End Select
   
   If chkFromMis.value Then
      pData(COL.C_FROM_MIS_FLAG) = YES_STATUS
   Else
      pData(COL.C_FROM_MIS_FLAG) = NO_STATUS
   End If
   
   pData(COL.C_EXP_CODE) = Trim$(txtCode.text)
   pData(COL.C_EXP_NAME_ABBR) = Trim$(txtNickName.text)
   pData(COL.C_EXP_NAME) = Trim$(txtName.text)
   
   If chkStatus.value Then
      pData(COL.C_STATUS) = ACTIVE_NAME
   Else
      pData(COL.C_STATUS) = CANCEL_NAME
   End If
   
   If chkBranchBudget.value Then
      pData(COL.C_BRANCH_BUDGET_FLAG) = YES_STATUS
   Else
      pData(COL.C_BRANCH_BUDGET_FLAG) = NO_STATUS
   End If
   
   If chkTransOut.value Then
      pData(COL.C_TRANS_OUT) = YES_STATUS
   Else
      pData(COL.C_TRANS_OUT) = NO_STATUS
   End If
   
   If chkTransIn.value Then
      pData(COL.C_TRANS_IN) = YES_STATUS
   Else
      pData(COL.C_TRANS_IN) = NO_STATUS
   End If
   
   pData(COL.C_EXP_GROUP_ID) = cboExpType.Text2
   pData(COL.C_EXP_GROUP_NAME) = cboExpType.text
   pData(COL.C_ORDER_NO) = Trim$(txtNo.text)
  
   mCArray.Add pData
   
   mChangeGroupId = True
   Call QueryOrderNo(mCArray, pData(COL.C_EXP_GROUP_ID), pData(COL.C_ORDER_NO), pData(COL.C_EXP_CODE))
   mCGridEX.Rebind
   
   grdData.row = mCArray.FindPattern(COL.C_EXP_CODE, str)
   
   Call ClearField
   
   If cboExpType.Visible And cboExpType.Enabled Then
      cboExpType.SetFocus
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"

   Call InitForm_Style(Me, True, True)
   iMode = Initial
   iModeList = Initial
   
   Call initGrid
   Call LoadCboData
   Call SetTabIndex
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
   lblNickName.Visible = False
   txtNickName.Visible = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If cboBudgetYear.Visible And cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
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

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 1
      End If
   Next obj
   
   cboType.listindex = -1
   cboExpType.text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cboBudgetYear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cboExpType.TabIndex = Index
   Index = Index + 1
   cboType.TabIndex = Index
   Index = Index + 1
   chkBranchBudget.TabIndex = Index
   Index = Index + 1
   chkFromMis.TabIndex = Index
   Index = Index + 1
   txtCode.TabIndex = Index
   Index = Index + 1
   txtNo.TabIndex = Index
   Index = Index + 1
   chkTransOut.TabIndex = Index
   Index = Index + 1
   chkTransIn.TabIndex = Index
   Index = Index + 1
   txtName.TabIndex = Index
   Index = Index + 1
   chkStatus.TabIndex = Index
   Index = Index + 1
   cmdAddList.TabIndex = Index
   Index = Index + 1
   cmdEditList.TabIndex = Index
   Index = Index + 1
   cmdDeleteList.TabIndex = Index
   Index = Index + 1
   cmdSaveList.TabIndex = Index
   Index = Index + 1
   cmdCancelList.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdAccountDetail.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim i As Long
   
   If cboExpType.text = "" Then
      MsgBox GetMsg(Missing_Data, lblExpType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboExpType.Visible And cboExpType.Enabled Then
         cboExpType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If cboType.listindex < 0 Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If cboType.Enabled Then cboType.SetFocus
'      GoTo BEFORE_EXIT
'   End If

   If Not AccValidate_Lengh(txtCode.text, lblCode.Caption, 3, 3, True) Then
      mLock.UnlockUI
      If txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtNo.text, lblNo.Caption, 1, 6, True) Then
      mLock.UnlockUI
      If txtNo.Visible And txtNo.Enabled Then
         txtNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtName.text, lblName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iModeList = Add Then
      i = 0
   ElseIf iModeList = Initial Or iModeList = Ready Then
      i = grdData.row
   End If
   
   If Not ChkDupGridData(mCArray, txtCode.text, i, COL.C_EXP_CODE, lblCode.Caption) Then
      mLock.UnlockUI
      If txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ChkDupGridData(mCArray, txtName.text, i, COL.C_EXP_NAME, lblName.Caption) Then
      mLock.UnlockUI
      If txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   '---------------- COMMAND ---------------
   Select Case Mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdAccountDetail.Visible = False
         cmdAccountDetail.Enabled = False
         
         cmdCopyExp.Visible = False: cmdCopyExp.Enabled = False
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdAccountDetail.Visible = False
         cmdAccountDetail.Enabled = False
         
         cmdCopyExp.Visible = False: cmdCopyExp.Enabled = False
      
      Case Edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdAccountDetail.Visible = False
         cmdAccountDetail.Enabled = False
         
         cmdCopyExp.Visible = False: cmdCopyExp.Enabled = False
      
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdAccountDetail.Visible = True
         cmdAccountDetail.Enabled = True
         
         cmdCopyExp.Visible = True: cmdCopyExp.Enabled = True
   
   End Select
   
   '---------------- CONTROL ---------------
   Select Case Mode
      Case Initial
         cboBudgetYear.Enabled = True
         Call setControl(False)
         
      Case Add
         If cboBudgetYear.ListCount > 0 Then
            cboBudgetYear.Enabled = False
         Else
            cboBudgetYear.Enabled = True
         End If
         Call setControl(False)
      
      Case Edit
         cboBudgetYear.Enabled = False
         Call setControl(True)
      
      Case Ready
         cboBudgetYear.Enabled = True
         Call setControl(False)
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetListMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         cmdAddList.Visible = False
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         cmdSaveList.Visible = False
         cmdSaveList.Enabled = False
         cmdCancelList.Visible = False
         cmdCancelList.Enabled = False
         grdData.Enabled = True
         Call setControl(False)
         
      Case Add
         cmdAddList.Visible = True
         cmdAddList.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
         cmdDeleteList.Visible = False
         cmdDeleteList.Enabled = False
         cmdSaveList.Visible = True
         cmdSaveList.Enabled = True
         cmdCancelList.Visible = True
         cmdCancelList.Enabled = True
         grdData.Enabled = False
         Call setControl(True)
                              
      Case Ready
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         If grdData.RowCount > 0 Then
            cmdEditList.Visible = True
            cmdEditList.Enabled = True
            cmdDeleteList.Visible = True
            cmdDeleteList.Enabled = True
            Call setControl(True)
        Else
            cmdEditList.Visible = False
            cmdEditList.Enabled = False
            cmdDeleteList.Visible = False
            cmdDeleteList.Enabled = False
            Call setControl(False)
         End If
         cmdSaveList.Visible = False
         cmdSaveList.Enabled = False
         cmdCancelList.Visible = False
         cmdCancelList.Enabled = False
         grdData.Enabled = True
      
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetListMode")
   Err.Raise gErrhandler.LastErrNo, "SetListMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mCArray(grdData.row, COL.C_BUDGET_TYPE)
      Case CONST_TEXT_BUDGET_TYPE_P
         cboType.listindex = 0
      Case CONST_TEXT_BUDGET_TYPE_O
         cboType.listindex = 1
      Case CONST_TEXT_BUDGET_TYPE_I
         cboType.listindex = 2
      Case CONST_TEXT_BUDGET_TYPE_H
         cboType.listindex = 3
      Case CONST_TEXT_BUDGET_TYPE_E
         cboType.listindex = 4
   End Select
   
   If mCArray(grdData.row, COL.C_FROM_MIS_FLAG) = YES_STATUS Then
      chkFromMis.value = 1
   Else
      chkFromMis.value = 0
   End If
   
   If mCArray(grdData.row, COL.C_BRANCH_BUDGET_FLAG) = YES_STATUS Then
      chkBranchBudget.value = 1
   Else
      chkBranchBudget.value = 0
   End If
   
   If mCArray(grdData.row, COL.C_TRANS_OUT) = YES_STATUS Then
      chkTransOut.value = 1
   Else
      chkTransOut.value = 0
   End If
   
   If mCArray(grdData.row, COL.C_TRANS_IN) = YES_STATUS Then
      chkTransIn.value = 1
   Else
      chkTransIn.value = 0
   End If
   
   cboExpType.text = mCArray(grdData.row, COL.C_EXP_GROUP_NAME)
   txtCode.text = mCArray(grdData.row, COL.C_EXP_CODE)
   txtNo.text = mCArray(grdData.row, COL.C_ORDER_NO)
   txtName.text = mCArray(grdData.row, COL.C_EXP_NAME)
   txtNickName.text = mCArray(grdData.row, COL.C_EXP_NAME_ABBR)
   txtCreateUser.text = mCArray(grdData.row, COL.C_CREATE_USER)
   txtCreateDate.text = mCArray(grdData.row, COL.C_CREATE_DATETIME)
   txtUpdateUser.text = mCArray(grdData.row, COL.C_UPDATE_USER)
   txtUpdateDate.text = mCArray(grdData.row, COL.C_UPDATE_DATETIME)
   
   If mCArray(grdData.row, COL.C_STATUS) = ACTIVE_NAME Then
      chkStatus.value = 1
   Else
      chkStatus.value = 0
   End If
   
   If mCArray(grdData.row, COL.C_USE_FLAG) = ACTIVE_CODE Then
      cboType.Enabled = False
      cboExpType.Enabled = False
      If mCArray(grdData.row, COL.C_BRANCH_USE_FLAG) = ACTIVE_CODE Then
         chkBranchBudget.Enabled = False
         chkTransOut.Enabled = False
         chkTransIn.Enabled = False
      Else
         If iMode = Edit Or iMode = Add Then
            chkBranchBudget.Enabled = True
            chkTransOut.Enabled = True
            chkTransIn.Enabled = True
         Else
            chkBranchBudget.Enabled = False
            chkTransOut.Enabled = False
            chkTransIn.Enabled = False
         End If
      End If
      chkFromMis.Enabled = False
      txtCode.Locked = True
      txtNo.Locked = True
      txtNickName.Locked = True
      txtName.Locked = True
      cmdDeleteList.Enabled = False
   Else
      If iMode = Edit Or iMode = Add Then
         cboType.Enabled = False
         chkFromMis.Enabled = True
         chkBranchBudget.Enabled = True
         chkTransOut.Enabled = True
         chkTransIn.Enabled = True
         cboExpType.Enabled = True
      Else
         cboType.Enabled = False
         chkFromMis.Enabled = False
         chkBranchBudget.Enabled = False
         chkTransOut.Enabled = False
         chkTransIn.Enabled = False
         cboExpType.Enabled = False
      End If
         txtCode.Locked = False
         txtNo.Locked = False
         txtNickName.Locked = False
         txtName.Locked = False
         cmdDeleteList.Enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
      
   sBudgetYear = Trim$(cboBudgetYear.text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstExpense", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
      
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.C_EXP_CODE, "EXP_CODE")
   Call cls.SetValue(COL.C_EXP_NAME, "EXP_NAME")
   Call cls.SetValue(COL.C_EXP_NAME_ABBR, "EXP_NAME_ABBR")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_FROM_MIS_FLAG, "FROM_MIS_FLAG")
   Call cls.SetValue(COL.C_USE_FLAG, "USE_FLAG")
   Call cls.SetValue(COL.C_BRANCH_USE_FLAG, "BRANCH_USE_FLAG")
   Call cls.SetValue(COL.C_EXP_ID, "EXP_ID")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.C_EXP_GROUP_ID, "EXP_GROUP_ID")
   Call cls.SetValue(COL.C_EXP_GROUP_NAME, "EXP_GROUP_NAME")
   Call cls.SetValue(COL.C_GROUP_ORDER_NO, "GROUP_ORDER_NO")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(COL.C_BRANCH_BUDGET_FLAG, "BRANCH_BUDGET_FLAG")
   Call cls.SetValue(COL.C_TRANS_OUT, "TRANS_OUT_FLAG")
   Call cls.SetValue(COL.C_TRANS_IN, "TRANS_IN_FLAG")
   
   For i = 0 To RowCount - 1
      pData(COL.C_BUDGET_TYPE) = cls.GetValue(COL.C_BUDGET_TYPE)
      pData(COL.C_EXP_CODE) = cls.GetValue(COL.C_EXP_CODE)
      pData(COL.C_EXP_NAME) = cls.GetValue(COL.C_EXP_NAME)
      pData(COL.C_EXP_NAME_ABBR) = cls.GetValue(COL.C_EXP_NAME_ABBR)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      pData(COL.C_FROM_MIS_FLAG) = cls.GetValue(COL.C_FROM_MIS_FLAG)
      pData(COL.C_USE_FLAG) = cls.GetValue(COL.C_USE_FLAG)
      pData(COL.C_BRANCH_USE_FLAG) = cls.GetValue(COL.C_BRANCH_USE_FLAG)
      pData(COL.C_EXP_ID) = cls.GetValue(COL.C_EXP_ID)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      pData(COL.C_EXP_GROUP_ID) = cls.GetValue(COL.C_EXP_GROUP_ID)
      pData(COL.C_EXP_GROUP_NAME) = cls.GetValue(COL.C_EXP_GROUP_NAME)
      pData(COL.C_GROUP_ORDER_NO) = cls.GetValue(COL.C_GROUP_ORDER_NO)
      pData(COL.C_ORDER_NO) = cls.GetValue(COL.C_ORDER_NO)
      pData(COL.C_BRANCH_BUDGET_FLAG) = cls.GetValue(COL.C_BRANCH_BUDGET_FLAG)
      pData(COL.C_TRANS_OUT) = cls.GetValue(COL.C_TRANS_OUT)
      pData(COL.C_TRANS_IN) = cls.GetValue(COL.C_TRANS_IN)
      
      Select Case pData(COL.C_BUDGET_TYPE)
         Case CONST_BUDGET_TYPE_P
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
         Case CONST_BUDGET_TYPE_O
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
         Case CONST_BUDGET_TYPE_I
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
         Case CONST_BUDGET_TYPE_H
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
         Case CONST_BUDGET_TYPE_E
            pData(COL.C_BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
      End Select
      
      If pData(COL.C_STATUS) = ACTIVE_CODE Then
         pData(COL.C_STATUS) = ACTIVE_NAME
      Else
         pData(COL.C_STATUS) = CANCEL_NAME
      End If
      
      If pData(COL.C_FROM_MIS_FLAG) = ACTIVE_CODE Then
         pData(COL.C_FROM_MIS_FLAG) = YES_STATUS
      Else
         pData(COL.C_FROM_MIS_FLAG) = NO_STATUS
      End If
      
      If pData(COL.C_BRANCH_BUDGET_FLAG) = ACTIVE_CODE Then
         pData(COL.C_BRANCH_BUDGET_FLAG) = YES_STATUS
      Else
         pData(COL.C_BRANCH_BUDGET_FLAG) = NO_STATUS
      End If
                 
       If pData(COL.C_TRANS_OUT) = ACTIVE_CODE Then
         pData(COL.C_TRANS_OUT) = YES_STATUS
      Else
         pData(COL.C_TRANS_OUT) = NO_STATUS
      End If
      
      If pData(COL.C_TRANS_IN) = ACTIVE_CODE Then
         pData(COL.C_TRANS_IN) = YES_STATUS
      Else
         pData(COL.C_TRANS_IN) = NO_STATUS
      End If
      
      mCArray.Add pData
   Next i
      
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadCboData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim lng_ColCount As Long
   Dim lng_ColBudGetYear As Long
   
   lng_ColCount = 1
   lng_ColBudGetYear = 0

   '----------------- Combo Budget Year ----------------
   LoadCboData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstExpenseBudgetYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   cboBudgetYear.Clear
   If RowCount > 0 Then
      Set cls = New clsPipeData
      Call cls.init(gSaSc, ColumnPipe, RowCount, lng_ColCount, rcode)
   
      Call cls.SetValue(lng_ColBudGetYear, "BUDGET_YEAR")
      
      For i = 0 To RowCount - 1
         cboBudgetYear.AddItem cls.GetValue(lng_ColBudGetYear)
      Next i
   End If
   
   '----------------- Combo Expense Type ----------------
    Call LoadCboExpenseType(cboExpType)
      
   '----------------- Combo Type ----------------
   cboType.Clear
   cboType.AddItem "บุคลากร"
   cboType.AddItem "ดำเนินงาน"
   cboType.AddItem "ลงทุน"
   cboType.AddItem "ลงทุนอื่น"
   cboType.AddItem "รายจ่ายอื่น"

   LoadCboData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub CountOrderNo(ByVal sExpGroupID As String, ByRef Cnt As Long)
On Error GoTo ErrHandle
   
   Dim i As Long
   
   Cnt = 0
   For i = 1 To mCArray.ItemCount
      If mCArray(i, COL.C_EXP_GROUP_ID) = sExpGroupID Then
         Cnt = Cnt + 1
      End If
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CountOrderNo")
   Err.Raise gErrhandler.LastErrNo, "CountOrderNo", gErrhandler.LastErrMsg
End Sub

Private Sub QueryOrderNo(ByRef pArray As CgrdArray, ByVal sExpGroupID As String, ByRef orderNo As String, ByVal sCode As String)
On Error GoTo ErrHandle
   
   Dim lngOrderNo As Long
   Dim tmpExpGroupID As String
   Dim lngCntOrderNo As Long
   Dim lngCntRow As Long
   Dim i As Long
   Dim j As Long
   Dim pData(COL.C_COUNT) As String
   Dim tmpArray As CgrdArray
   Dim currentRow As Long
   Dim bMoveUp As Boolean
   
   Set tmpArray = New CgrdArray
   Call tmpArray.init(COL.C_COUNT)
   
   tmpArray.Clear
   
   tmpExpGroupID = ""
   For i = 1 To pArray.ItemCount
      tmpExpGroupID = pArray(i, COL.C_EXP_GROUP_ID)
      For j = 1 To tmpArray.ItemCount
         If tmpArray(j, COL.C_EXP_GROUP_ID) = tmpExpGroupID Then
            GoTo NEXT_LOOP
         End If
      Next j
      
      For j = 1 To pArray.ItemCount
         If pArray(j, COL.C_EXP_GROUP_ID) = tmpExpGroupID Then
         
            pData(COL.C_BUDGET_TYPE) = pArray(j, COL.C_BUDGET_TYPE)
            pData(COL.C_EXP_CODE) = pArray(j, COL.C_EXP_CODE)
            pData(COL.C_EXP_NAME) = pArray(j, COL.C_EXP_NAME)
            pData(COL.C_EXP_NAME_ABBR) = pArray(j, COL.C_EXP_NAME_ABBR)
            pData(COL.C_STATUS) = pArray(j, COL.C_STATUS)
            pData(COL.C_FROM_MIS_FLAG) = pArray(j, COL.C_FROM_MIS_FLAG)
            pData(COL.C_USE_FLAG) = pArray(j, COL.C_USE_FLAG)
            pData(COL.C_BRANCH_USE_FLAG) = pArray(j, COL.C_BRANCH_USE_FLAG)
            pData(COL.C_EXP_ID) = pArray(j, COL.C_EXP_ID)
            pData(COL.C_BUDGET_YEAR) = pArray(j, COL.C_BUDGET_YEAR)
            pData(COL.C_CREATE_USER) = pArray(j, COL.C_CREATE_USER)
            pData(COL.C_CREATE_DATETIME) = pArray(j, COL.C_CREATE_DATETIME)
            pData(COL.C_UPDATE_USER) = pArray(j, COL.C_UPDATE_USER)
            pData(COL.C_UPDATE_DATETIME) = pArray(j, COL.C_UPDATE_DATETIME)
            pData(COL.C_EXP_GROUP_ID) = pArray(j, COL.C_EXP_GROUP_ID)
            pData(COL.C_EXP_GROUP_NAME) = pArray(j, COL.C_EXP_GROUP_NAME)
            pData(COL.C_GROUP_ORDER_NO) = pArray(j, COL.C_GROUP_ORDER_NO)
            pData(COL.C_ORDER_NO) = pArray(j, COL.C_ORDER_NO)
            pData(COL.C_BRANCH_BUDGET_FLAG) = pArray(j, COL.C_BRANCH_BUDGET_FLAG)
            pData(COL.C_TRANS_OUT) = pArray(j, COL.C_TRANS_OUT)
            pData(COL.C_TRANS_IN) = pArray(j, COL.C_TRANS_IN)
            
            tmpArray.Add pData
         End If
      Next j
         
NEXT_LOOP:
   Next i
   
   pArray.Clear
   Call CloneMarray(tmpArray, pArray)
   tmpExpGroupID = ""
   lngCntRow = 0
   For i = 1 To pArray.ItemCount
      If pArray(i, COL.C_EXP_GROUP_ID) <> sExpGroupID Then
         If pArray(i, COL.C_EXP_GROUP_ID) <> tmpExpGroupID Then
            tmpExpGroupID = pArray(i, COL.C_EXP_GROUP_ID)
            lngOrderNo = 1
         End If
         pArray(i, COL.C_ORDER_NO) = lngOrderNo
         
         lngOrderNo = lngOrderNo + 1
         lngCntRow = lngCntRow + 1
      Else
         lngCntOrderNo = 0
         currentRow = mCArray.FindPattern(COL.C_EXP_CODE, sCode)
         If i = currentRow Then
            Call CountOrderNo(sExpGroupID, lngCntOrderNo)
         
            If val(orderNo) > lngCntOrderNo Then
               pArray(i, COL.C_ORDER_NO) = lngCntOrderNo
            End If
            
            bMoveUp = False
            For j = lngCntRow + 1 To lngCntRow + lngCntOrderNo
               If mCArray(j + 1, COL.C_EXP_GROUP_ID) = sExpGroupID Then
                  If val(mCArray(j, COL.C_ORDER_NO)) > val(mCArray(j + 1, COL.C_ORDER_NO)) Then
                     Call mCArray.MoveRow(j + 1, j)
                     If j + 1 = lngCntRow + lngCntOrderNo Then
                        bMoveUp = True
                     End If
                  End If
               End If
            Next j
            
            For j = lngCntRow + lngCntOrderNo To lngCntRow + 1 Step -1
               If mCArray(j - 1, COL.C_EXP_GROUP_ID) = sExpGroupID Then
                  If val(mCArray(j, COL.C_ORDER_NO)) < val(mCArray(j - 1, COL.C_ORDER_NO)) Then
                     Call mCArray.MoveRow(j - 1, j)
                  ElseIf val(mCArray(j, COL.C_ORDER_NO)) = val(mCArray(j - 1, COL.C_ORDER_NO)) Then
                     If Not mChangeGroupId Then
                        Call mCArray.MoveRow(j - 1, j)
                     ElseIf bMoveUp Then
                        Call mCArray.MoveRow(j - 1, j)
                     End If
                  End If
               End If
            Next j
            
            lngOrderNo = 1
            For j = lngCntRow + 1 To lngCntRow + lngCntOrderNo
               pArray(j, COL.C_ORDER_NO) = lngOrderNo
               lngOrderNo = lngOrderNo + 1
            Next j
         End If
      End If
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "QueryOrderNo")
   Err.Raise gErrhandler.LastErrNo, "QueryOrderNo", gErrhandler.LastErrMsg
End Sub

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long

   Dim sBUDGET_YEAR As String
   Dim sROW_COUNT As String
   Dim sBUDGET_TYPE As String
   Dim sFROM_MIS_FLAG As String
   Dim sSTATUS As String
   Dim sBRANCH_BUDGET_FLAG As String
   Dim sTRANS_OUT_FLAG As String
   Dim sTRANS_IN_FLAG As String
   

   SaveData = False

   sBUDGET_YEAR = Trim$(cboBudgetYear.text)
   sROW_COUNT = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", sROW_COUNT) Then GoTo BEFORE_EXIT
   
   For i = 0 To sROW_COUNT - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_ID", mCArray(i + 1, COL.C_EXP_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_CODE", Trim$(mCArray(i + 1, COL.C_EXP_CODE)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_NAME", Trim$(mCArray(i + 1, COL.C_EXP_NAME)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_NAME_ABBR", Trim$(mCArray(i + 1, COL.C_EXP_NAME_ABBR)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EXP_GROUP_ID", Trim$(mCArray(i + 1, COL.C_EXP_GROUP_ID)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ORDER_NO", Trim$(mCArray(i + 1, COL.C_ORDER_NO)), i) Then GoTo BEFORE_EXIT
      sBUDGET_TYPE = mCArray(i + 1, COL.C_BUDGET_TYPE)
      Select Case sBUDGET_TYPE
         Case CONST_TEXT_BUDGET_TYPE_P
            sBUDGET_TYPE = CONST_BUDGET_TYPE_P
         Case CONST_TEXT_BUDGET_TYPE_O
            sBUDGET_TYPE = CONST_BUDGET_TYPE_O
         Case CONST_TEXT_BUDGET_TYPE_I
            sBUDGET_TYPE = CONST_BUDGET_TYPE_I
         Case CONST_TEXT_BUDGET_TYPE_H
            sBUDGET_TYPE = CONST_BUDGET_TYPE_H
         Case CONST_TEXT_BUDGET_TYPE_E
            sBUDGET_TYPE = CONST_BUDGET_TYPE_E
      End Select
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE, i) Then GoTo BEFORE_EXIT
      sSTATUS = mCArray(i + 1, COL.C_STATUS)
      If sSTATUS = ACTIVE_NAME Then
         sSTATUS = ACTIVE_CODE
      Else
         sSTATUS = CANCEL_CODE
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "STATUS", sSTATUS, i) Then GoTo BEFORE_EXIT
      
      sFROM_MIS_FLAG = mCArray(i + 1, COL.C_FROM_MIS_FLAG)
      If sFROM_MIS_FLAG = YES_STATUS Then
         sFROM_MIS_FLAG = ACTIVE_CODE
      Else
         sFROM_MIS_FLAG = CANCEL_CODE
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "FROM_MIS_FLAG", sFROM_MIS_FLAG, i) Then GoTo BEFORE_EXIT
      
      'ข้อมูลเงินโอนขายบิล
      sBRANCH_BUDGET_FLAG = mCArray(i + 1, COL.C_BRANCH_BUDGET_FLAG)
      If sBRANCH_BUDGET_FLAG = YES_STATUS Then
         sBRANCH_BUDGET_FLAG = ACTIVE_CODE
      Else
         sBRANCH_BUDGET_FLAG = CANCEL_CODE
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "BRANCH_BUDGET_FLAG", sBRANCH_BUDGET_FLAG, i) Then GoTo BEFORE_EXIT
            
      'ถัวจ่ายออก ต้องให้ส่วนการอนุมัติ
      sTRANS_OUT_FLAG = mCArray(i + 1, COL.C_TRANS_OUT)
      If sTRANS_OUT_FLAG = YES_STATUS Then
         sTRANS_OUT_FLAG = ACTIVE_CODE
      Else
         sTRANS_OUT_FLAG = CANCEL_CODE
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "TRANS_OUT_FLAG", sTRANS_OUT_FLAG, i) Then GoTo BEFORE_EXIT
      
      'ถัวจ่ายเข้า ต้องให้ส่วนการอนุมัติ
      sTRANS_IN_FLAG = mCArray(i + 1, COL.C_TRANS_IN)
      If sTRANS_IN_FLAG = YES_STATUS Then
         sTRANS_IN_FLAG = ACTIVE_CODE
      Else
         sTRANS_IN_FLAG = CANCEL_CODE
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "TRANS_IN_FLAG", sTRANS_IN_FLAG, i) Then GoTo BEFORE_EXIT
      
   Next i

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A1_InsExpense", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = Edit
      If Not modUtil.CallService(gSaSc, "A1_UpdExpense", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sBUDGET_YEAR As String

   DeleteData = False
   
   sBUDGET_YEAR = Trim$(cboBudgetYear.text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelExpense", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "งบ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าใช้จ่าย", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อรายการค่าใช้จ่าย", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป็นข้อมูลโอนขายบิล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป็นข้อมูลวัสดุเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถัวจ่ายออก ส่วนกลางต้องอนุมัติ", 3, jgexAlignCenter, , , True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ถัวจ่ายเข้า ส่วนกลางต้องอนุมัติ", 3, jgexAlignCenter, , , True)

   m_TotalWidth = 16
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub setControl(pFlag As Boolean)
On Error GoTo ErrHandle

   cboExpType.Enabled = pFlag
   cboType.Enabled = False
   chkFromMis.Enabled = pFlag
   chkBranchBudget.Enabled = pFlag
   chkTransOut.Enabled = pFlag
   chkTransIn.Enabled = pFlag
   txtCode.Locked = Not pFlag
   txtNo.Locked = Not pFlag
   txtNickName.Locked = Not pFlag
   txtName.Locked = Not pFlag
   chkStatus.Enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setControl")
   Err.Raise gErrhandler.LastErrNo, "setControl", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS180 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call SetFocusGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'เพิ่มเติมเช็คข้อมูลก่อนเพิ่มรายการบัญชีค่าใช้จ่าย ซึ่งจะต้องแมพกับข้อมูลรหัสบัญชีประจำปีนั้น ว่ามีการแมพรหัสบัญชีประจำปีนั้นๆ ไว้หรือยัง ถ้ายังให้ขึ้นข้อความแจ้ง
Private Function CheckAccountMapping() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim useOrgId As String
Dim useOrgCenter As String
Dim mBudgetYear As String

   pSASD = gSaSc.SASDAlloc
   useOrgId = gUser.ORG_ID
   useOrgCenter = gUser.ORG_CENTER
   mBudgetYear = cboBudgetYear.text
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", useOrgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", useOrgId) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstAccountLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   RowCount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   If RowCount <= 0 Then
          CheckAccountMapping = False
   Else
          CheckAccountMapping = True
   End If
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CheckAccountMapping")
   Err.Raise gErrhandler.LastErrNo, "CheckAccountMapping", gErrhandler.LastErrMsg
End Function

Private Sub findLastColRemove(ByVal pArray As CgrdArray, ByVal remGroup As String, ByVal remCode As String, ByVal remOrder As String, ByRef sCode As String, ByRef sOrderNo As String, ByVal sGroup As String)
On Error GoTo ErrHandle
   

   Dim endFor As Boolean
   Dim i As Long
   Dim j As Long
   Dim tmpArray As CgrdArray
   endFor = False
   For i = 1 To pArray.ItemCount
      For j = 1 To COL.C_COUNT
         If pArray(i, COL.C_EXP_GROUP_ID) = remGroup _
         And pArray(i, COL.C_EXP_CODE) = remCode _
         And pArray(i, COL.C_ORDER_NO) = remOrder Then
                         sGroup = pArray(i + 1, COL.C_EXP_GROUP_ID)
                         sCode = pArray(i + 1, COL.C_EXP_CODE)
                         sOrderNo = pArray(i + 1, COL.C_ORDER_NO)
                         endFor = True
                         Exit For
         End If
         Next j
         If endFor Then
               Exit For
         End If
      Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "findLastColRemove")
   Err.Raise gErrhandler.LastErrNo, "findLastColRemove", gErrhandler.LastErrMsg
End Sub
