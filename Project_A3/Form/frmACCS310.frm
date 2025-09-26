VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS310 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   15
      Top             =   6705
      Width           =   1300
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   0
      TabIndex        =   16
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraReceipt 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกรับใบเสร็จ"
         Height          =   1635
         Left            =   90
         TabIndex        =   22
         Top             =   4980
         Width           =   11505
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   4125
            Style           =   1  'Graphical
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1065
            Width           =   375
         End
         Begin VB.ComboBox cboSellerReceiptType 
            Height          =   315
            Left            =   3000
            Style           =   2  'Dropdown List
            TabIndex        =   28
            Top             =   690
            Width           =   2565
         End
         Begin VB.CheckBox chkReceipt 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รับใบเสร็จ"
            Height          =   225
            Left            =   150
            TabIndex        =   24
            Top             =   375
            Width           =   1125
         End
         Begin VB.CommandButton cmdReceipt 
            Caption         =   "บันทึกรับใบเสร็จฯ"
            Height          =   315
            Left            =   9780
            TabIndex        =   14
            Top             =   1050
            Width           =   1600
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   4140
            Style           =   1  'Graphical
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   315
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   3015
            TabIndex        =   11
            Top             =   315
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSellerReceiptNo 
            Height          =   315
            Left            =   7230
            TabIndex        =   13
            Top             =   1080
            Width           =   1905
            _ExtentX        =   3360
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Height          =   315
            Index           =   3
            Left            =   3000
            TabIndex        =   30
            Top             =   1065
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   3
            Left            =   1575
            TabIndex        =   27
            Top             =   1125
            Width           =   1320
         End
         Begin VB.Label lblSellerReceiptType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทใบเสร็จรับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1365
            TabIndex        =   26
            Top             =   750
            Width           =   1560
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับใบเสร็จรับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   2
            Left            =   1395
            TabIndex        =   25
            Top             =   375
            Width           =   1515
         End
         Begin VB.Label lblSellerReceiptNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ใบเสร็จรับเงิน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   5820
            TabIndex        =   23
            Top             =   1125
            Width           =   1365
         End
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1605
         Left            =   90
         TabIndex        =   17
         Top             =   150
         Width           =   11505
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   6410
            Style           =   2  'Dropdown List
            TabIndex        =   33
            Top             =   750
            Width           =   1900
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2295
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   330
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   315
            Left            =   9870
            TabIndex        =   8
            Top             =   375
            Width           =   1500
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   5175
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   750
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   750
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   315
            Left            =   9870
            TabIndex        =   9
            Top             =   720
            Width           =   1500
         End
         Begin EMS.SmartTextBox txtReqNoFrom 
            Height          =   315
            Left            =   1590
            TabIndex        =   3
            Top             =   1170
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   10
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
            Height          =   315
            Index           =   0
            Left            =   1605
            TabIndex        =   4
            Top             =   750
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   1
            Left            =   4050
            TabIndex        =   6
            Top             =   750
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2700
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   345
            Width           =   5610
            _ExtentX        =   9895
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "สำนักเครื่องกลและสื่อสาร"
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Left            =   1605
            TabIndex        =   0
            Top             =   330
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReqNoTo 
            Height          =   315
            Left            =   4035
            TabIndex        =   31
            Top             =   1170
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxLength       =   10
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
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5835
            TabIndex        =   34
            Top             =   810
            Width           =   465
         End
         Begin VB.Label lblReqNoTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3750
            TabIndex        =   32
            Top             =   1230
            Width           =   180
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ขอเบิก"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   720
            TabIndex        =   21
            Top             =   810
            Width           =   780
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   810
            TabIndex        =   20
            Top             =   390
            Width           =   690
         End
         Begin VB.Label lblReqNoFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   855
            TabIndex        =   19
            Top             =   1230
            Width           =   645
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   3750
            TabIndex        =   18
            Top             =   810
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3075
         Left            =   120
         TabIndex        =   10
         Top             =   1860
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   5424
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
         FormatStyle(1)  =   "frmACCS310.frx":0000
         FormatStyle(2)  =   "frmACCS310.frx":015C
         FormatStyle(3)  =   "frmACCS310.frx":020C
         FormatStyle(4)  =   "frmACCS310.frx":02C0
         FormatStyle(5)  =   "frmACCS310.frx":0398
         FormatStyle(6)  =   "frmACCS310.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS310.frx":0530
      End
   End
End
Attribute VB_Name = "frmACCS310"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS310"
Private Const SCREEN_ID = "ACCS310"
Private Const TITLE_NAME = "บันทึกรับใบเสร็จรับเงินของผู้ขาย (เบิกจ่ายตรงฯ)"

Private Enum GCOL
   C_SEQUENCE
   C_REQ_NO
   C_REQ_DATE
   C_REQ_NAME
   C_DOC_AMT
   C_REQ_AMT
   C_TRANSFERRED_DATE
   C_MONEY_RECEIVE_DATE
   C_RECEIVE_BOOK_NO
   C_SELLER_RECEIPT_NO
   C_SELLER_RECEIPT_DATE
   C_REQ_ID
   C_REQ_PER_ID
   C_SELLER_RECEIPT_TYPE
   C_COUNT
End Enum

Private Const CA_REQ_DATE_FROM = 0
Private Const CA_REQ_DATE_TO = 1
Private Const CA_MONEY_RECEIVE_DATE = 2
Private Const CA_SELLER_RECEIPT_DATE = 3

Private Const STATUS_0 = 0
Private Const STATUS_1 = 1

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Activate()
On Error GoTo ErrHandle
   
   frmMain.cStatusBar1.FormNo = Me.tag
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   Call mLock.Init(Me)
   
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListRequestForReceipt Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearCondition
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdReceipt_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim intCurrentRow As Integer
   
   If Not ValidateDetail Then
      GoTo BEFORE_EXIT
   End If
   
   If Not UpdateRequestReceipt Then
      GoTo BEFORE_EXIT
   End If
   
   intCurrentRow = grdData.row
   
   Call ClearGrid
   Call ClearDetail
   
   If Not ListRequestForReceipt(False) Then
      GoTo BEFORE_EXIT
   End If
   
   grdData.row = intCurrentRow

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdReceipt_Click")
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrgCode, txtOrgName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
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

Private Sub chkReceipt_Click()
On Error GoTo ErrHandle
   
   If chkReceipt.value = CHK_TRUE Then
      Call FillDetail(False)
      Call SetDetailSubMode(False, True)
   ElseIf chkReceipt.value = CHK_FALSE Then
      Call ClearDetail
      Call SetDetailSubMode(False, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkReceipt_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   Call FillDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Select Case Index
      Case CA_REQ_DATE_FROM, CA_REQ_DATE_TO
         Call ClearGrid
         Call ClearDetail
      Case Else
         'Do Nothing
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrgCode) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrgCode.Text = clsOrg.ORG_FULLCODE
   txtOrgName.Text = clsOrg.ORG_NAME
   mskOrgCode.tag = clsOrg.ORG_ID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoFrom_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoFrom_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReqNoFrom)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoTo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   Call ClearDetail
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReqNoTo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReqNoTo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNoTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSellerReceiptNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSellerReceiptNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSellerReceiptNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ฎีกา", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ขอเบิก", 18, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ขอเบิก", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนเงิน", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับใบเสร็จรับเงิน", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีธนาคาร", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบเสร็จรับเงิน", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ใบเสร็จรับเงิน", 15, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_PER_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SELLER_RECEIPT_TYPE", 0, jgexAlignCenter, , , False)

   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.Init(GCOL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtReqNoFrom.MaxLength = 10
   txtReqNoTo.MaxLength = 10
   txtSellerReceiptNo.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode.TabIndex = Index
   Index = Index + 1
   cmdOrg.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index
   Index = Index + 1
   mskDate(CA_REQ_DATE_FROM).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_REQ_DATE_FROM).TabIndex = Index
   Index = Index + 1
   mskDate(CA_REQ_DATE_TO).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_REQ_DATE_TO).TabIndex = Index
   Index = Index + 1
   cboStatus.TabIndex = Index
   Index = Index + 1
   txtReqNoFrom.TabIndex = Index
   Index = Index + 1
   txtReqNoTo.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   chkReceipt.TabIndex = Index
   Index = Index + 1
   mskDate(CA_MONEY_RECEIVE_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_MONEY_RECEIVE_DATE).TabIndex = Index
   Index = Index + 1
   cboSellerReceiptType.TabIndex = Index
   Index = Index + 1
   mskDate(CA_SELLER_RECEIPT_DATE).TabIndex = Index
   Index = Index + 1
   cmdDate(CA_SELLER_RECEIPT_DATE).TabIndex = Index
   Index = Index + 1
   txtSellerReceiptNo.TabIndex = Index
   Index = Index + 1
   cmdReceipt.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.tag = SCREEN_ID
   cmdSearch.tag = "SEARCH"
   cmdReceipt.tag = "SAVE_RECEIPT"
   Call InitForm_Style(Me)
   
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mskOrgCode.tag = gUser.ORG_ID
   
   mskOrgCode.Enabled = False
   cmdOrg.Enabled = False
   
   cboStatus.Clear
   cboStatus.AddItem "ยังไม่บันทึกรับใบเสร็จ"
   cboStatus.AddItem "บันทึกรับใบเสร็จแล้ว"
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.listindex = 2
   
   cboSellerReceiptType.Clear
   cboSellerReceiptType.AddItem ""
   cboSellerReceiptType.AddItem "ใบเสร็จรับเงิน/ใบกำกับภาษี"
   cboSellerReceiptType.AddItem "ใบเสร็จรับเงิน"
   cboSellerReceiptType.listindex = 0
   
   Call SetDetailMode
   
   SendKeys "{TAB}"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   If mskOrgCode.Enabled Then
      mskOrgCode.Text = gConstOrgFormat
      txtOrgName.Text = ""
   End If
   
   mskDate(CA_REQ_DATE_FROM).Text = gConstMskDate
   mskDate(CA_REQ_DATE_TO).Text = gConstMskDate
   cboStatus.listindex = 2
   txtReqNoFrom.Text = ""
   txtReqNoTo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   Call SetDetailMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearDetail(Optional pClearChk As Boolean = True)
On Error GoTo ErrHandle
   
   If pClearChk Then
      chkReceipt.value = CHK_FALSE
   End If
   
   mskDate(CA_MONEY_RECEIVE_DATE).Text = gConstMskDate
   cboSellerReceiptType.listindex = -1
   mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
   txtSellerReceiptNo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearDetail")
   Err.Raise gErrhandler.LastErrNo, "ClearDetail", gErrhandler.LastErrMsg
End Sub

Private Sub FillDetail(Optional ByVal pFillChk As Boolean = True)
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(mCArray(grdData.row, GCOL.C_MONEY_RECEIVE_DATE)) <> 0 Then
      If pFillChk Then
         chkReceipt.value = CHK_TRUE
      End If
      
      mskDate(CA_MONEY_RECEIVE_DATE).Text = mCArray(grdData.row, GCOL.C_MONEY_RECEIVE_DATE)
      cboSellerReceiptType.listindex = DecodeSellerReceiptType(mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_TYPE))
      If Len(mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_DATE)) <> 0 Then
         mskDate(CA_SELLER_RECEIPT_DATE).Text = mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_DATE)
      Else
         mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
      End If
      txtSellerReceiptNo.Text = mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_NO)
      
   Else
      If pFillChk Then
         chkReceipt.value = CHK_FALSE
      End If
      
      mskDate(CA_MONEY_RECEIVE_DATE).Text = gConstMskDate
      cboSellerReceiptType.listindex = DecodeSellerReceiptType(mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_TYPE))
      
      If Len(mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_DATE)) <> 0 Then
         mskDate(CA_SELLER_RECEIPT_DATE).Text = mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_DATE)
      Else
         mskDate(CA_SELLER_RECEIPT_DATE).Text = gConstMskDate
      End If
      
      txtSellerReceiptNo.Text = mCArray(grdData.row, GCOL.C_SELLER_RECEIPT_NO)
      
   End If
   
   Call SetDetailMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillDetail")
   Err.Raise gErrhandler.LastErrNo, "FillDetail", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailMode()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount <> 0 Then
      If Len(mCArray(grdData.row, GCOL.C_MONEY_RECEIVE_DATE)) <> 0 Then
         Call SetDetailSubMode(False, True)
      Else
         Call SetDetailSubMode(False, False)
      End If
   Else
      Call SetDetailSubMode(True, False)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetDetailSubMode(ByVal pFrameLocked As Boolean, ByVal pChkEnabled As Boolean)
On Error GoTo ErrHandle
   
   If pChkEnabled Then
      chkReceipt.Enabled = Not pFrameLocked
      lblDate(CA_MONEY_RECEIVE_DATE).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
      mskDate(CA_MONEY_RECEIVE_DATE).Enabled = Not pFrameLocked
      cmdDate(CA_MONEY_RECEIVE_DATE).Enabled = Not pFrameLocked
      lblSellerReceiptType.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
      cboSellerReceiptType.Enabled = False
      lblDate(CA_SELLER_RECEIPT_DATE).ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
      mskDate(CA_SELLER_RECEIPT_DATE).Enabled = Not pFrameLocked
      cmdDate(CA_SELLER_RECEIPT_DATE).Enabled = Not pFrameLocked
      lblSellerReceiptNo.ForeColor = IIf(pFrameLocked, CONST_TEXT_BLACK, CONST_TEXT_BLUE)
      txtSellerReceiptNo.Enabled = Not pFrameLocked
      cmdReceipt.Enabled = Not pFrameLocked And cBoolTag(cmdReceipt.tag)
   Else
      chkReceipt.Enabled = Not pFrameLocked
      lblDate(CA_MONEY_RECEIVE_DATE).ForeColor = CONST_TEXT_BLACK
      mskDate(CA_MONEY_RECEIVE_DATE).Enabled = False
      cmdDate(CA_MONEY_RECEIVE_DATE).Enabled = False
      lblSellerReceiptType.ForeColor = CONST_TEXT_BLACK
      cboSellerReceiptType.Enabled = False
      lblDate(CA_SELLER_RECEIPT_DATE).ForeColor = CONST_TEXT_BLACK
      mskDate(CA_SELLER_RECEIPT_DATE).Enabled = False
      cmdDate(CA_SELLER_RECEIPT_DATE).Enabled = False
      lblSellerReceiptNo.ForeColor = CONST_TEXT_BLACK
      txtSellerReceiptNo.Enabled = False
      
      If Len(mCArray(grdData.row, GCOL.C_MONEY_RECEIVE_DATE)) <> 0 Then
         cmdReceipt.Enabled = Not pFrameLocked And cBoolTag(cmdReceipt.tag)
      Else
         cmdReceipt.Enabled = False
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDetailSubMode")
   Err.Raise gErrhandler.LastErrNo, "SetDetailSubMode", gErrhandler.LastErrMsg
End Sub

Private Function DecodeSellerReceiptType(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case SELLER_RECEIPT_TYPE_V
         DecodeSellerReceiptType = 1
      Case SELLER_RECEIPT_TYPE_N
         DecodeSellerReceiptType = 2
      Case Else
         DecodeSellerReceiptType = 2
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeSellerReceiptType")
   Err.Raise gErrhandler.LastErrNo, "DecodeSellerReceiptType", gErrhandler.LastErrMsg
End Function

Private Function EncodeSellerReceiptType(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 1
         EncodeSellerReceiptType = SELLER_RECEIPT_TYPE_V
      Case 2
         EncodeSellerReceiptType = SELLER_RECEIPT_TYPE_N
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeSellerReceiptType")
   Err.Raise gErrhandler.LastErrNo, "EncodeSellerReceiptType", gErrhandler.LastErrMsg
End Function

Private Function EncodeStatus(Index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case Index
      Case 0
         EncodeStatus = STATUS_0
      Case 1
         EncodeStatus = STATUS_1
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeSellerReceiptType")
   Err.Raise gErrhandler.LastErrNo, "EncodeSellerReceiptType", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Not AccValidate_Org_Ex(mskOrgCode, txtOrgName, lblOrg.Caption, True) Then
      mLock.UnlockUI
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_REQ_DATE_FROM), mskDate(CA_REQ_DATE_TO), "วันที่ขอเบิก (จาก) ", "วันที่ขอเบิก (ถึง) ", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_REQ_DATE_FROM).Enabled Then
               mskDate(CA_REQ_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_REQ_DATE_TO).Enabled Then
               mskDate(CA_REQ_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_TextBox_FromTo(txtReqNoFrom, txtReqNoTo, "เลขที่ฎีกา (จาก) ", "เลขที่ฎีกา (ถึง) ", False, False, TextBoxStyle_String, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If txtReqNoFrom.Enabled Then
               txtReqNoFrom.SetFocus
            End If
         Case ERR_TYPE_TO
            If txtReqNoTo.Enabled Then
               txtReqNoTo.SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ValidateDetail() As Boolean
On Error GoTo ErrHandle
   
   ValidateDetail = False
   
   If chkReceipt.value = CHK_TRUE Then
      If Not AccValidate_Date(mskDate(CA_MONEY_RECEIVE_DATE).Text, lblDate(CA_MONEY_RECEIVE_DATE).Caption, True, True) Then
         mLock.UnlockUI
         If mskDate(CA_MONEY_RECEIVE_DATE).Enabled Then
            mskDate(CA_MONEY_RECEIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date_Compare(mskDate(CA_MONEY_RECEIVE_DATE).Text, mCArray(grdData.row, GCOL.C_REQ_DATE), lblDate(CA_MONEY_RECEIVE_DATE).Caption, "วันที่ขอเบิก", DATECMP_LESSER) Then
         mLock.UnlockUI
         If mskDate(CA_MONEY_RECEIVE_DATE).Enabled Then
            mskDate(CA_MONEY_RECEIVE_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If cboSellerReceiptType.listindex <= 0 Then
         MsgBox GetMsg(Require_Data_Combo, lblSellerReceiptType.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboSellerReceiptType.Enabled Then
            cboSellerReceiptType.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not AccValidate_Date(mskDate(CA_SELLER_RECEIPT_DATE).Text, lblDate(CA_SELLER_RECEIPT_DATE).Caption, True, True) Then
         mLock.UnlockUI
         If mskDate(CA_SELLER_RECEIPT_DATE).Enabled Then
            mskDate(CA_SELLER_RECEIPT_DATE).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Len(Trim$(txtSellerReceiptNo.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, lblSellerReceiptNo.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtSellerReceiptNo.Enabled Then
            txtSellerReceiptNo.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateDetail")
   Err.Raise gErrhandler.LastErrNo, "ValidateDetail", gErrhandler.LastErrMsg
End Function

Private Function ListRequestForReceipt(Optional ByVal pShowDataNotFound As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strReqDateFrom As String
   Dim strReqDateTo As String
   Dim strReqNoFrom As String
   Dim strReqNoTo As String
   Dim strStatus As String
   
   ListRequestForReceipt = False
   
   strServiceName = "A3_LstRequestForReceipt"
   
   mCArray.Clear
   mCGridEX.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = mskOrgCode.tag
   strReqDateFrom = DateDMY2YMD(mskDate(CA_REQ_DATE_FROM).Text)
   strReqDateTo = DateDMY2YMD(mskDate(CA_REQ_DATE_TO).Text)
   strReqNoFrom = txtReqNoFrom.Text
   strReqNoTo = txtReqNoTo.Text
   strStatus = EncodeStatus(cboStatus.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_REQ_DATE", strReqDateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TO_REQ_DATE", strReqDateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "FROM_REQ_NO", strReqNoFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "TO_REQ_NO", strReqNoTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, pShowDataNotFound) Then
      GoTo BEFORE_EXIT
   End If

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_REQ_ID, "REQ_ID")
      Call .SetValue(GCOL.C_REQ_PER_ID, "REQ_PER_ID")
      Call .SetValue(GCOL.C_REQ_NO, "REQ_NO")
      Call .SetValue(GCOL.C_REQ_DATE, "REQ_DATE")
      Call .SetValue(GCOL.C_REQ_NAME, "REQ_NAME")
      Call .SetValue(GCOL.C_DOC_AMT, "DOC_AMT")
      Call .SetValue(GCOL.C_REQ_AMT, "REQ_AMT")
      Call .SetValue(GCOL.C_TRANSFERRED_DATE, "TRANSFERRED_DATE")
      Call .SetValue(GCOL.C_RECEIVE_BOOK_NO, "RECEIVE_BOOK_NO")
      Call .SetValue(GCOL.C_MONEY_RECEIVE_DATE, "MONEY_RECEIVE_DATE")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_TYPE, "SELLER_RECEIPT_TYPE")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_NO, "SELLER_RECEIPT_NO")
      Call .SetValue(GCOL.C_SELLER_RECEIPT_DATE, "SELLER_RECEIPT_DATE")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_REQ_ID) = .GetValue(GCOL.C_REQ_ID)
         strData(GCOL.C_REQ_PER_ID) = .GetValue(GCOL.C_REQ_PER_ID)
         strData(GCOL.C_REQ_NO) = .GetValue(GCOL.C_REQ_NO)
         strData(GCOL.C_REQ_DATE) = ThaiDate(.GetValue(GCOL.C_REQ_DATE))
         strData(GCOL.C_REQ_NAME) = .GetValue(GCOL.C_REQ_NAME)
         strData(GCOL.C_DOC_AMT) = Format_Number(.GetValue(GCOL.C_DOC_AMT))
         strData(GCOL.C_REQ_AMT) = Format_Number(.GetValue(GCOL.C_REQ_AMT))
         strData(GCOL.C_TRANSFERRED_DATE) = ThaiDate(.GetValue(GCOL.C_TRANSFERRED_DATE))
         strData(GCOL.C_RECEIVE_BOOK_NO) = .GetValue(GCOL.C_RECEIVE_BOOK_NO)
         strData(GCOL.C_MONEY_RECEIVE_DATE) = ThaiDate(.GetValue(GCOL.C_MONEY_RECEIVE_DATE))
         strData(GCOL.C_SELLER_RECEIPT_TYPE) = .GetValue(GCOL.C_SELLER_RECEIPT_TYPE)
         strData(GCOL.C_SELLER_RECEIPT_NO) = .GetValue(GCOL.C_SELLER_RECEIPT_NO)
         strData(GCOL.C_SELLER_RECEIPT_DATE) = ThaiDate(.GetValue(GCOL.C_SELLER_RECEIPT_DATE))
            
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEX.Rebind
   
   ListRequestForReceipt = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListRequestForReceipt")
   Err.Raise gErrhandler.LastErrNo, "ListRequestForReceipt", gErrhandler.LastErrMsg
End Function

Private Function UpdateRequestReceipt() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim strReqID As String
   Dim strReqPerID As String
   Dim strSetValueFlag As String
   Dim strMoneyReceiveDate As String
   Dim strSellerReceiptNo As String
   Dim strSellerReceiptType As String
   Dim strSellerReceiptDate As String
   
   UpdateRequestReceipt = False
   
   strServiceName = "A3_UpdRequestReceipt"

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strReqID = mCArray(grdData.row, GCOL.C_REQ_ID)
   strReqPerID = mCArray(grdData.row, GCOL.C_REQ_PER_ID)
   strSetValueFlag = IIf(chkReceipt.value = CHK_TRUE, FLAG_Y, FLAG_N)
   strMoneyReceiveDate = DateDMY2YMD(mskDate(CA_MONEY_RECEIVE_DATE).Text)
   strSellerReceiptNo = Trim$(txtSellerReceiptNo.Text)
   strSellerReceiptType = EncodeSellerReceiptType(cboSellerReceiptType.listindex)
   strSellerReceiptDate = DateDMY2YMD(mskDate(CA_SELLER_RECEIPT_DATE).Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "REQ_ID", strReqID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "REQ_PER_ID", strReqPerID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SET_VALUE_FLAG", strSetValueFlag) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "MONEY_RECEIVE_DATE", strMoneyReceiveDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_NO", strSellerReceiptNo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_TYPE", strSellerReceiptType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "SELLER_RECEIPT_DATE", strSellerReceiptDate) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Update(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateRequestReceipt = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateRequestReceipt")
   Err.Raise gErrhandler.LastErrNo, "UpdateRequestReceipt", gErrhandler.LastErrMsg
End Function
