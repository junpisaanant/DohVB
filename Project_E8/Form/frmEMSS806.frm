VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS806 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7425
   ClientLeft      =   570
   ClientTop       =   2295
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7425
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   540
      Left            =   75
      TabIndex        =   23
      Top             =   6555
      Width           =   11535
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10110
         TabIndex        =   21
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   120
         TabIndex        =   20
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   90
      TabIndex        =   22
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2080
         Left            =   120
         TabIndex        =   24
         Top             =   150
         Width           =   11340
         Begin VB.ComboBox cboApproveStatus 
            Height          =   315
            Left            =   6135
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   1680
            Width           =   2325
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   4
            Left            =   6855
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1275
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   325
            Index           =   3
            Left            =   3180
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1650
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   0
            Left            =   5355
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   480
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10110
            TabIndex        =   18
            Top             =   195
            Width           =   1125
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10110
            TabIndex        =   19
            Top             =   615
            Width           =   1125
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00FF0000&
            Height          =   1140
            Left            =   5790
            TabIndex        =   14
            Top             =   105
            Width           =   4290
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เลือกทั้งหมด"
               Height          =   240
               Index           =   2
               Left            =   45
               TabIndex        =   17
               Top             =   855
               Width           =   4065
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เครื่องจักรกลอายุเกินอายุใช้งานมาตรฐานเกิน X เท่า"
               Height          =   240
               Index           =   1
               Left            =   45
               TabIndex        =   16
               Top             =   540
               Width           =   4020
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เครื่องจักรกลอายุเกินอายุใช้งานมาตรฐานไม่เกิน X เท่า"
               Height          =   240
               Index           =   0
               Left            =   45
               TabIndex        =   15
               Top             =   225
               Value           =   -1  'True
               Width           =   4155
            End
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   2
            Left            =   2625
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   885
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   1
            Left            =   2625
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1275
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Index           =   1
            Left            =   3020
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   1275
            Width           =   2720
            _ExtentX        =   4789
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
         Begin EMS.SmartTextBox txtTypeCode 
            Height          =   315
            Left            =   1905
            TabIndex        =   3
            Top             =   885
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
         Begin EMS.SmartTextBox txtDescMachType 
            Height          =   315
            Left            =   3020
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   885
            Width           =   2720
            _ExtentX        =   4789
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
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1905
            TabIndex        =   0
            Top             =   495
            Width           =   690
            _ExtentX        =   1217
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
         Begin EMS.SmartTextBox txtDocNo1 
            Height          =   315
            Left            =   3900
            TabIndex        =   1
            Top             =   495
            Width           =   1425
            _ExtentX        =   2514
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Index           =   1
            Left            =   1905
            TabIndex        =   6
            Top             =   1275
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskMachine 
            Height          =   330
            Left            =   1905
            TabIndex        =   12
            Top             =   1650
            Width           =   1230
            _ExtentX        =   2170
            _ExtentY        =   582
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Index           =   4
            Left            =   7290
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1275
            Width           =   2760
            _ExtentX        =   4868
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Index           =   4
            Left            =   6135
            TabIndex        =   9
            Top             =   1275
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtTimesNo 
            Height          =   315
            Left            =   9360
            TabIndex        =   34
            Top             =   1650
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   999999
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
         Begin VB.Label lblTimesNo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ครั้งที่"
            Height          =   195
            Left            =   8860
            TabIndex        =   33
            Top             =   1710
            Width           =   375
         End
         Begin VB.Label lblApproveStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "การเสนอ"
            Height          =   195
            Left            =   5415
            TabIndex        =   32
            Top             =   1740
            Width           =   645
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5880
            TabIndex        =   30
            Top             =   1335
            Width           =   180
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   270
            TabIndex        =   29
            Top             =   1718
            Width           =   1560
         End
         Begin VB.Label lblDocNo1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึกจน.1 "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2700
            TabIndex        =   28
            Top             =   555
            Width           =   1170
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   525
            TabIndex        =   27
            Top             =   555
            Width           =   1305
         End
         Begin VB.Label lblEq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   75
            TabIndex        =   26
            Top             =   945
            Width           =   1755
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   570
            TabIndex        =   25
            Top             =   1335
            Width           =   1260
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4220
         Left            =   120
         TabIndex        =   35
         Top             =   2260
         Width           =   11310
         _ExtentX        =   19950
         _ExtentY        =   7435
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
         FormatStyle(1)  =   "frmEMSS806.frx":0000
         FormatStyle(2)  =   "frmEMSS806.frx":015C
         FormatStyle(3)  =   "frmEMSS806.frx":020C
         FormatStyle(4)  =   "frmEMSS806.frx":02C0
         FormatStyle(5)  =   "frmEMSS806.frx":0398
         FormatStyle(6)  =   "frmEMSS806.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS806.frx":0530
      End
   End
End
Attribute VB_Name = "frmEMSS806"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS806"
Private Const SCREEN_ID = "EMSS806"
Private Const TITLE_NAME = "สืบค้นข้อมูลค่าเช่าและค่าใช้จ่ายเครื่องจักรกลที่ขอจำหน่าย"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 25
Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1 ' หมายเลขเครื่องจักรกล
Private Const CONST_ORG_CODE_SCODE = 2 '  รหัสหน่วยงานEx. 51000   -> VB. 510-00

Private Const CONST_RENT_AMOUNT_1 = 3 ' ค่าเช่าต่อปี
Private Const CONST_EXPENSE_AMOUNT_1 = 4 ' ค่าซ่อมต่อปี
Private Const CONST_UTILIZATION_1 = 5 ' UTILIZATION(%)

Private Const CONST_RENT_AMOUNT_2 = 6 ' ค่าเช่าต่อปี
Private Const CONST_EXPENSE_AMOUNT_2 = 7 ' ค่าซ่อมต่อปี
Private Const CONST_UTILIZATION_2 = 8 ' UTILIZATION(%)

Private Const CONST_RENT_AMOUNT_3 = 9 ' ค่าเช่าต่อปี
Private Const CONST_EXPENSE_AMOUNT_3 = 10 ' ค่าซ่อมต่อปี
Private Const CONST_UTILIZATION_3 = 11 ' UTILIZATION(%)

Private Const CONST_RENT_AMOUNT_4 = 12 ' ค่าเช่าต่อปี
Private Const CONST_EXPENSE_AMOUNT_4 = 13 ' ค่าซ่อมต่อปี
Private Const CONST_UTILIZATION_4 = 14 ' UTILIZATION(%)

Private Const CONST_RENT_AMOUNT_5 = 15 ' ค่าเช่าต่อปี
Private Const CONST_EXPENSE_AMOUNT_5 = 16 ' ค่าซ่อมต่อปี
Private Const CONST_UTILIZATION_5 = 17 ' UTILIZATION(%)

Private Const CONST_APPROVE_STATUS = 18 'การเสนอ
Private Const CONST_EQ_STATUS_NAME = 19 'สถานะเครื่องจักร
Private Const CONST_TIMES_NO = 20 'ครั้งที่

Private Const CONST_BUDGET_YEAR = 21 ' ปีงบประมาณ
Private Const CONST_EQ_TYPE_NAME = 22 'ประเภทเครื่องจักรกล
Private Const CONST_EQ_CAP_NAME = 23 ' สมรรถนะ

Private Const CONST_EQ_NAME = 24 'ประเภทเครื่องจักรกล/สมรรถนะ

Private Const RENT_AMOUNT_NAME = "ค่าเช่า ปี "
Private Const EXPENSE_AMOUNT_RENT_NAME = "ค่าซ่อม ปี "
Private Const UTILIZATION_NAME = "UTIL ปี "

Private Const KEY_RENT_AMOUNT = "RENT_AMOUNT_"
Private Const KEY_EXPENSE_AMOUNT = "EXPENSE_AMOUNT_"
Private Const KEY_UTILIZATION = "UTILIZATION_AMOUNT_"


Private Sub cboApproveStatus_Click()
On Error GoTo ErrHandle
   
   Select Case cboApproveStatus.listindex
      Case 0
         lblTimesNo.Visible = False
         txtTimesNo.Visible = False
      Case 1
         lblTimesNo.Visible = True
         txtTimesNo.Visible = True
      Case 2
         lblTimesNo.Visible = True
         txtTimesNo.Visible = True
   End Select
   
   txtTimesNo.Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboApproveStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   

Call ClearGrid
Call ClearTextBox
Call ClearMachine
cboApproveStatus.listindex = 2
Call cboApproveStatus_Click

ctlPrintFile.ClearField
ctlPrintFile.enabled = False
mLock.UnlockUI
If txtYear.enabled Then txtYear.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearTextBox()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

MskAddress(1).Text = gConstOrgAddressFormat
MskAddress(4).Text = gConstOrgAddressFormat
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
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

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      'frmEMSS813.FrmCaption = "ค้นหาเลขที่บันทึกข้อความ จน1."
      'frmEMSS813.Show 1
      Call ShowPopUpDocNo
   ElseIf Index = 1 Or Index = 4 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(Index)
   ElseIf Index = 2 Then
      Call ShowPopUpMachineType 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 3 Then
      Call ShowPopUpMachine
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

Private Sub ShowPopUpMachine()
On Error GoTo ErrHandle
Dim frm As frmEMSS821
Dim sMachine As String
Set frm = New frmEMSS821
frm.gCase = gconstCaseQUERY
Load frm
frm.show vbModal
If frm.gConfirm Then
   sMachine = frm.gDOH_NO
   Unload frm
   mLock.UnlockUI
   MskMachine.Text = sMachine
   Call ClearGrid
   If MskMachine.enabled Then MskMachine.SetFocus
Else
   Unload frm
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachine")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachine", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpOrg_Addresss(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gAMPHUR_LEVEL = "Y"
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS806
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   MskAddress(Index).Text = sOrgCode
   MskAddress(Index).tag = frm.gORG_ID
   txtDescAdderss(Index).Text = frm.gOrg_Name
   Call ClearGrid
   mLock.UnlockUI
   If MskAddress(Index).enabled Then MskAddress(Index).SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Function GetDefineAge() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(2) As String
Dim sYear As String
Dim sMsgThai As String
Dim mServiceName As String
GetDefineAge = False


sYear = Trim$(txtYear.Text)

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
mServiceName = "E8_GetDefineAge"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   sMsgThai = "จำนวนเท่าของอายุการใช้งานมาตรฐาน" & vbNewLine & "กรุณากำหนดจำนวนเท่าของอายุการใช้งานมาตรฐานก่อน"
   Call GetResMsg(0, GetMsg(No_Data_Found, sMsgThai), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

GetDefineAge = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetDefineAge")
   Err.Raise gErrhandler.LastErrNo, "GetDefineAge", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim lngRowCount As Long, lngResult As Long, lngRowCurrent As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim in_SERVICE_OPTION As String, in_DOC_NO As String
Dim in_BUDGET_YEAR As String, in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String, in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String, in_FLAG_EXCEED As String
Dim in_BUDGET_YEAR_FROM As String, in_BUDGET_YEAR_TO As String
Dim in_DOH_NO As String
Dim in_TIMES_NO As String

Dim out_ORG_CODE_SCODE As String, out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String, out_EQ_CAP_NAME As String
Dim out_BUDGET_YEAR As String, out_RENT_AMOUNT As String
Dim out_EXPENSE_AMOUNT As String, out_UTILIZATION As String
Dim out_APPROVE_STATUS As String, out_TIMES_NO As String
Dim out_EQ_STATUS_NAME As String

Dim lng_ORG_CODE_SCODE As Long, lng_DOH_NO As Long
Dim lng_EQ_TYPE_NAME As Long, lng_EQ_CAP_NAME As Long
Dim lng_BUDGET_YEAR As Long, lng_RENT_AMOUNT As Long
Dim lng_EXPENSE_AMOUNT As Long, lng_UTILIZATION As Long
Dim lng_APPROVE_STATUS As Long, lng_TIMES_NO As Long
Dim lng_EQ_STATUS_NAME As Long

Dim s_RENT_AMOUNT As String, s_EXPENSE_AMOUNT As String
Dim s_UTILIZATION As String
Dim COL_RENT_AMOUNT As Long, COL_EXPENSE_AMOUNT As Long
Dim COL_UTILIZATION As Long
Dim sLikeDocNo As String
Dim mServiceName As String
Dim blnEOF As Boolean
Dim sSplit As Variant

LoadData = False
mCArray.Clear
mCGridEx.Rebind

Select Case cboApproveStatus.listindex
   Case 0
      in_SERVICE_OPTION = "1"
   Case 1
      in_SERVICE_OPTION = "3"
      in_TIMES_NO = txtTimesNo.Text
   Case 2
      in_SERVICE_OPTION = "5"
      in_TIMES_NO = txtTimesNo.Text
End Select

in_BUDGET_YEAR = Trim$(txtYear.Text)
in_BUDGET_YEAR_FROM = val(in_BUDGET_YEAR) - 5
in_BUDGET_YEAR_TO = val(in_BUDGET_YEAR) - 1
If MskAddress(1).Text <> gConstOrgAddressFormat Then
   in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(MskAddress(1).Text), False)
   in_ORG_CODE_SCODE_TO = in_ORG_CODE_SCODE_FROM
End If
If MskAddress(4).Text <> gConstOrgAddressFormat Then
   in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(MskAddress(4).Text), False)
End If

in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCode.Text)
in_EQ_TYPE_CODE_TO = in_EQ_TYPE_CODE_FROM
in_DOC_NO = Trim$(txtDocNo1.Text)
If OptType(0).value Then
   in_FLAG_EXCEED = Trim$(DISPOSAL_TYPE_NO_EXCEED)
ElseIf OptType(1).value Then
   in_FLAG_EXCEED = Trim$(DISPOSAL_TYPE_EXCEED)
Else
   in_FLAG_EXCEED = ""
End If
in_DOC_NO = ReplaceStarWithPercent(in_DOC_NO, sLikeDocNo)
in_DOH_NO = Replace$(Format_Machine(MskMachine.Text, False), "_", "")

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "TIMES_NO", in_TIMES_NO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_FROM", in_BUDGET_YEAR_FROM) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_TO", in_BUDGET_YEAR_TO) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "LIKE_DOC_NO", sLikeDocNo) Then GoTo BEFORE_EXIT
If in_DOC_NO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
End If

If in_ORG_CODE_SCODE_FROM <> "" And in_ORG_CODE_SCODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_FROM", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
End If

If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
End If

If in_FLAG_EXCEED <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED) Then GoTo BEFORE_EXIT
End If

If in_DOH_NO <> "" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
End If

mServiceName = "E8_RepEMSR802"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
sData = gSaSc.SASDGetValue(rcode, RET_CODE)
If val(sData) = RET_DATA_NOT_FOUND Then
   mCGridEx.Rebind
   Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, RET_MSG)
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
out_EQ_TYPE_NAME = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
out_EQ_CAP_NAME = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
out_RENT_AMOUNT = SASDGetValue(gSaSc, rcode, "RENT_AMOUNT")
out_EXPENSE_AMOUNT = SASDGetValue(gSaSc, rcode, "EXPENSE_AMOUNT")
out_UTILIZATION = SASDGetValue(gSaSc, rcode, "UTILIZATION")
out_APPROVE_STATUS = SASDGetValue(gSaSc, rcode, "APPROVE_STATUS")
out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")
out_EQ_STATUS_NAME = SASDGetValue(gSaSc, rcode, "EQ_STATUS_NAME")

lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
ReDim pData(CONST_COL_COUNT - 1) As String

lng_ORG_CODE_SCODE = 1: lng_DOH_NO = 1
lng_EQ_TYPE_NAME = 1: lng_EQ_CAP_NAME = 1
lng_BUDGET_YEAR = 1: lng_RENT_AMOUNT = 1
lng_EXPENSE_AMOUNT = 1: lng_UTILIZATION = 1
lng_APPROVE_STATUS = 1: lng_TIMES_NO = 1
lng_EQ_STATUS_NAME = 1
lngRowCurrent = 1


For i = 1 To lngRowCount

   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
   pData(CONST_BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_EQ_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & pData(CONST_EQ_CAP_NAME)
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   s_RENT_AMOUNT = Format_Number(GetParam(out_RENT_AMOUNT, lng_RENT_AMOUNT, blnEOF), 2, False)
   s_EXPENSE_AMOUNT = Format_Number(GetParam(out_EXPENSE_AMOUNT, lng_EXPENSE_AMOUNT, blnEOF), 2, False)
   s_UTILIZATION = Format_Number(GetParam(out_UTILIZATION, lng_UTILIZATION, blnEOF), 2, False)
   pData(CONST_APPROVE_STATUS) = GetParam(out_APPROVE_STATUS, lng_APPROVE_STATUS, blnEOF)
'   pData(CONST_TIMES_NO) = GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF)
   pData(CONST_EQ_STATUS_NAME) = GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF)
   
   COL_RENT_AMOUNT = FindColumnHeader(KEY_RENT_AMOUNT & pData(CONST_BUDGET_YEAR)) ' หาว่าอยู่ตรง Column ไหน
   COL_EXPENSE_AMOUNT = FindColumnHeader(KEY_EXPENSE_AMOUNT & pData(CONST_BUDGET_YEAR)) ' หาว่าอยู่ตรง Column ไหน
   COL_UTILIZATION = FindColumnHeader(KEY_UTILIZATION & pData(CONST_BUDGET_YEAR)) ' หาว่าอยู่ตรง Column ไหน
   pData(COL_RENT_AMOUNT - 1) = s_RENT_AMOUNT
   pData(COL_EXPENSE_AMOUNT - 1) = s_EXPENSE_AMOUNT
   pData(COL_UTILIZATION - 1) = s_UTILIZATION
   
   
   lngResult = mCArray.FindItem(CONST_DOH_NO, pData(CONST_DOH_NO))
   If lngResult <> 0 Then  'มี Record นั้นอยู่แล้ว
      mCArray.data(lngResult, COL_RENT_AMOUNT - 1) = pData(COL_RENT_AMOUNT - 1)
      mCArray.data(lngResult, COL_EXPENSE_AMOUNT - 1) = pData(COL_EXPENSE_AMOUNT - 1)
      mCArray.data(lngResult, COL_UTILIZATION - 1) = pData(COL_UTILIZATION - 1)
   Else ' ยังไม่มี
      pData(CONST_NO) = lngRowCurrent
      mCArray.Add pData
      lngRowCurrent = lngRowCurrent + 1
   End If
   DoEvents
Next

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

Private Function FindColumnHeader(ByVal sKey As String) As Long
On Error GoTo ErrHandle
Dim i As Long

For i = 1 To grdEX.Columns.count
   If Trim$(sKey) = Trim$(grdEX.Columns(i).tag) Then
      FindColumnHeader = i
      Exit For
   End If
Next

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FindColumnHeader")
   Err.Raise gErrhandler.LastErrNo, "FindColumnHeader", gErrhandler.LastErrMsg
End Function

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sDOC_NO As String
Dim errcode As Long
Dim FrmPopUp As frmEMSS820

Set FrmPopUp = New frmEMSS820
FrmPopUp.gCase = gConstCaseJN1
FrmPopUp.gService_Type = "JN1"
FrmPopUp.gNotIncludeOrgID = True
Load FrmPopUp

FrmPopUp.show vbModal
If FrmPopUp.gConfirm Then
   sDOC_NO = FrmPopUp.gDocNo1
   txtDocNo1.Text = sDOC_NO
   Call ClearGrid
End If

Unload FrmPopUp

mLock.UnlockUI
If txtDocNo1.enabled Then txtDocNo1.SetFocus

BEFORE_EXIT:
   If Not FrmPopUp Is Nothing Then Set FrmPopUp = Nothing
   Exit Sub
ErrHandle:
   If Not FrmPopUp Is Nothing Then Set FrmPopUp = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpDocNo")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpDocNo", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpMachineType()
On Error GoTo ErrHandle

Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCaseTYPE_MACHINE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหา" & lblEq.Caption
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      txtTypeCode.Text = frm.gEQ_TYPE_CODE
      txtDescMachType.Text = frm.gEQ_TYPE_NAME
      Call ClearGrid
   End If
End If
Unload frm
mLock.UnlockUI
If txtTypeCode.enabled Then txtTypeCode.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
ctlPrintFile.enabled = True
If Not ValidateData Then GoTo BEFORE_EXIT
If Not GetDefineAge Then GoTo BEFORE_EXIT
If Not LoadData Then
   ctlPrintFile.enabled = True
   GoTo BEFORE_EXIT
End If
Call bSetUI(Ready)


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

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pCondition As String
   Dim separateChar As String
   separateChar = ""
   If Len(Trim$(txtYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblYear.Caption & " " & txtYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDocNo1.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblDocNo1.Caption & " " & txtDocNo1.Text
      separateChar = ","
   End If
   If OptType(2).value = False Then
      Select Case True
         Case OptType(0)
            pCondition = pCondition & separateChar & " ประเภท " & OptType(0).Caption
         Case OptType(1)
            pCondition = pCondition & separateChar & " ประเภท " & OptType(1).Caption
      End Select
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss(1).Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & MskAddress(1).Text & " " & txtDescAdderss(1).Text
      If Len(Trim$(txtDescAdderss(4).Text)) > 0 Then
         pCondition = pCondition & ", ถึง :" & MskAddress(4).Text & " " & txtDescAdderss(4).Text
      End If
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachType.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblEq.Caption & ":" & txtTypeCode.Text & " " & txtDescMachType.Text
      separateChar = ","
   End If
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.PaperSize = pprA4
   ctlPrintFile.MarginLeft = 400
   ctlPrintFile.MarginRight = 400
   ctlPrintFile.Orientation = orLandscape
   ctlPrintFile.FontSize = 10
'   ctlPrintFile.HeaderFormat = "^4|^7|^5|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|"
'   ctlPrintFile.DataFormat = "^4|^7|^5|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|^4|"
   ctlPrintFile.GridData = grdEX
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   Call ctlPrintFile.ReadyPrint
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintFile_BeforePrint")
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
    Set frmEMSS805 = Nothing
    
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
   
   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call ClearMachine
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   
   cboApproveStatus.Clear
   cboApproveStatus.AddItem "ก่อนเสนอพิจารณา"
   cboApproveStatus.AddItem "หลังเสนอพิจารณา"
   cboApproveStatus.AddItem "ทั้งหมด"
   cboApproveStatus.listindex = 2
   
   MskAddress(1).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderss(1).Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year

   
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

Private Sub ClearMachine()
On Error GoTo ErrHandle

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      MskMachine.Mask = gConstMachineMask9
      MskMachine.Text = gConstMachineFormat9
   Else ' นอกเงินทุน
      MskMachine.Mask = gConstMachineMask8
      MskMachine.Text = gConstMachineFormat8
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearMachine")
   Err.Raise gErrhandler.LastErrNo, "ClearMachine", gErrhandler.LastErrMsg
End Sub

Private Sub InitialGrid()
On Error GoTo ErrHandle


Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ" & vbCrLf & "ที่", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "เครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่อง" & vbCrLf & "จักรกล", 3, jgexAlignCenter)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, RENT_AMOUNT_NAME, 2, jgexAlignRight) '1
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, EXPENSE_AMOUNT_RENT_NAME, 2, jgexAlignRight)  '1
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, UTILIZATION_NAME, 2, jgexAlignRight)  '1

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, RENT_AMOUNT_NAME, 2, jgexAlignRight) '2
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, EXPENSE_AMOUNT_RENT_NAME, 2, jgexAlignRight) '2
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, UTILIZATION_NAME, 2, jgexAlignRight) '2

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, RENT_AMOUNT_NAME, 2, jgexAlignRight) '3
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, EXPENSE_AMOUNT_RENT_NAME, 2, jgexAlignRight) '3
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, UTILIZATION_NAME, 2, jgexAlignRight) '3

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, RENT_AMOUNT_NAME, 2, jgexAlignRight) '4
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, EXPENSE_AMOUNT_RENT_NAME, 2, jgexAlignRight) '4
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, UTILIZATION_NAME, 2, jgexAlignRight) '4

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, RENT_AMOUNT_NAME, 2, jgexAlignRight) '5
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, EXPENSE_AMOUNT_RENT_NAME, 2, jgexAlignRight) '5
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, UTILIZATION_NAME, 2, jgexAlignRight) '5

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การเสนอ", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเครื่องจักร", 3, jgexAlignLeft)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_YEAR", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_TYPE_NAME", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_CAP_NAME", 0, jgexAlignCenter, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด" & vbCrLf & "เครื่องจักรกล", 0, jgexAlignLeft, , , False)

m_TotalWidth = 20

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)

mCGridEx.ColumnFormat(CONST_RENT_AMOUNT_1 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_EXPENSE_AMOUNT_1 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_UTILIZATION_1 + 1) = cfNumberFloat

mCGridEx.ColumnFormat(CONST_RENT_AMOUNT_2 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_EXPENSE_AMOUNT_2 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_UTILIZATION_2 + 1) = cfNumberFloat

mCGridEx.ColumnFormat(CONST_RENT_AMOUNT_3 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_EXPENSE_AMOUNT_3 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_UTILIZATION_3 + 1) = cfNumberFloat

mCGridEx.ColumnFormat(CONST_RENT_AMOUNT_4 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_EXPENSE_AMOUNT_4 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_UTILIZATION_4 + 1) = cfNumberFloat

mCGridEx.ColumnFormat(CONST_RENT_AMOUNT_5 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_EXPENSE_AMOUNT_5 + 1) = cfNumberFloat
mCGridEx.ColumnFormat(CONST_UTILIZATION_5 + 1) = cfNumberFloat

mCGridEx.AutoSortColumn = False
mCGridEx.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Change_GridHeader(Optional ByVal sYear1 As String = "", Optional ByVal sYear2 As String = "", Optional ByVal sYear3 As String = "", Optional ByVal sYear4 As String = "", Optional ByVal sYear5 As String = "")
On Error GoTo ErrHandle

   grdEX.Columns(CONST_RENT_AMOUNT_1 + 1).Caption = RENT_AMOUNT_NAME & vbCrLf & sYear1
   grdEX.Columns(CONST_RENT_AMOUNT_1 + 1).tag = Trim$(KEY_RENT_AMOUNT & sYear1)
   
   grdEX.Columns(CONST_EXPENSE_AMOUNT_1 + 1).Caption = EXPENSE_AMOUNT_RENT_NAME & vbCrLf & sYear1
   grdEX.Columns(CONST_EXPENSE_AMOUNT_1 + 1).tag = Trim$(KEY_EXPENSE_AMOUNT & sYear1)
   
   grdEX.Columns(CONST_UTILIZATION_1 + 1).Caption = UTILIZATION_NAME & vbCrLf & sYear1
   grdEX.Columns(CONST_UTILIZATION_1 + 1).tag = Trim$(KEY_UTILIZATION & sYear1)
   
   grdEX.Columns(CONST_RENT_AMOUNT_2 + 1).Caption = RENT_AMOUNT_NAME & vbCrLf & sYear2
   grdEX.Columns(CONST_RENT_AMOUNT_2 + 1).tag = Trim$(KEY_RENT_AMOUNT & sYear2)
   
   grdEX.Columns(CONST_EXPENSE_AMOUNT_2 + 1).Caption = EXPENSE_AMOUNT_RENT_NAME & vbCrLf & sYear2
   grdEX.Columns(CONST_EXPENSE_AMOUNT_2 + 1).tag = Trim$(KEY_EXPENSE_AMOUNT & sYear2)
   
   grdEX.Columns(CONST_UTILIZATION_2 + 1).Caption = UTILIZATION_NAME & vbCrLf & sYear2
   grdEX.Columns(CONST_UTILIZATION_2 + 1).tag = Trim$(KEY_UTILIZATION & sYear2)
   
   grdEX.Columns(CONST_RENT_AMOUNT_3 + 1).Caption = RENT_AMOUNT_NAME & vbCrLf & sYear3
   grdEX.Columns(CONST_RENT_AMOUNT_3 + 1).tag = Trim$(KEY_RENT_AMOUNT & sYear3)
   
   grdEX.Columns(CONST_EXPENSE_AMOUNT_3 + 1).Caption = EXPENSE_AMOUNT_RENT_NAME & vbCrLf & sYear3
   grdEX.Columns(CONST_EXPENSE_AMOUNT_3 + 1).tag = Trim$(KEY_EXPENSE_AMOUNT & sYear3)
   
   grdEX.Columns(CONST_UTILIZATION_3 + 1).Caption = UTILIZATION_NAME & vbCrLf & sYear3
   grdEX.Columns(CONST_UTILIZATION_3 + 1).tag = Trim$(KEY_UTILIZATION & sYear3)
   
   grdEX.Columns(CONST_RENT_AMOUNT_4 + 1).Caption = RENT_AMOUNT_NAME & vbCrLf & sYear4
   grdEX.Columns(CONST_RENT_AMOUNT_4 + 1).tag = Trim$(KEY_RENT_AMOUNT & sYear4)
   
   grdEX.Columns(CONST_EXPENSE_AMOUNT_4 + 1).Caption = EXPENSE_AMOUNT_RENT_NAME & vbCrLf & sYear4
   grdEX.Columns(CONST_EXPENSE_AMOUNT_4 + 1).tag = Trim$(KEY_EXPENSE_AMOUNT & sYear4)
   
   grdEX.Columns(CONST_UTILIZATION_4 + 1).Caption = UTILIZATION_NAME & vbCrLf & sYear4
   grdEX.Columns(CONST_UTILIZATION_4 + 1).tag = Trim$(KEY_UTILIZATION & sYear4)
   
   grdEX.Columns(CONST_RENT_AMOUNT_5 + 1).Caption = RENT_AMOUNT_NAME & vbCrLf & sYear5
   grdEX.Columns(CONST_RENT_AMOUNT_5 + 1).tag = Trim$(KEY_RENT_AMOUNT & sYear5)
   
   grdEX.Columns(CONST_EXPENSE_AMOUNT_5 + 1).Caption = EXPENSE_AMOUNT_RENT_NAME & vbCrLf & sYear5
   grdEX.Columns(CONST_EXPENSE_AMOUNT_5 + 1).tag = Trim$(KEY_EXPENSE_AMOUNT & sYear5)
   
   grdEX.Columns(CONST_UTILIZATION_5 + 1).Caption = UTILIZATION_NAME & vbCrLf & sYear5
   grdEX.Columns(CONST_UTILIZATION_5 + 1).tag = Trim$(KEY_UTILIZATION & sYear5)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Change_GridHeader")
   Err.Raise gErrhandler.LastErrNo, "Change_GridHeader", gErrhandler.LastErrMsg
End Sub

Private Function bSetUI(enScrMode As Enum_ScrMode) As Boolean
On Error GoTo ErrHandle
   Select Case enScrMode
      Case Enum_ScrMode.Initial
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = False
      Case Enum_ScrMode.Ready
         cmdExit.Visible = True: cmdExit.enabled = True
         ctlPrintFile.enabled = True
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function

Private Sub MskAddress_Change(Index As Integer)
On Error GoTo ErrHandle


txtDescAdderss(Index).Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddress(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDescAdderss As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSaSc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSaSc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSaSc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSaSc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSaSc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSaSc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSaSc, rcode, "STATUS")
pData(10) = SASDGetValue(gSaSc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDescAdderss.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Long

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub



Private Sub MskAddress_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress(Index), "ศูนย์เดรื่องจักรกล", txtDescAdderss(Index)) Then GoTo BEFORE_EXIT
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

Private Sub MskMachine_Change()
On Error GoTo ErrHandle

   Call ClearGrid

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
   Err.Raise gErrhandler.LastErrNo, "MskMachine_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskMachine_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If MskMachine.Text <> gConstMachineFormat8 Or MskMachine.Text <> gConstMachineFormat9 Then
         'Check DohNo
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

Private Sub OptType_Click(Index As Integer)
On Error GoTo ErrHandle


Call ClearGrid



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OptType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo1_Change()
On Error GoTo ErrHandle


Call ClearGrid



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo1_GotFocus()
On Error GoTo ErrHandle


Call SetHighLightTextBox(txtDocNo1)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   ctlPrintFile.ClearField
   ctlPrintFile.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sCode As String
Dim errcode As Long

If KeyCode = vbKeyReturn Then
      If Trim$(txtDocNo1.Text) <> "" Then
         sCode = Trim$(txtDocNo1.Text)
         If Not Check_JN1(errcode, "E", sCode) Then GoTo BEFORE_EXIT
      End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_JN1(ByRef errcode As Long, ByVal sServiceType As String, sCode As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim mServiceName As String

Check_JN1 = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", sServiceType) Then GoTo BEFORE_EXIT

If sServiceType = "S" Then
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "JN1_ID", sCode) Then GoTo BEFORE_EXIT
Else
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", sCode) Then GoTo BEFORE_EXIT
   'If Not modutil.SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
End If


mServiceName = "E8_GetJN1"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
If rcode <= 0 Then
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "เลขที่บันทึกข้อความ จน.1", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   Call GetResMsg(0, GetMsg(No_Data_Found, "เลขที่บันทึกข้อความ จน.1"), , vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, "เลขที่บันทึกข้อความ จน.1", sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

Check_JN1 = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Check_JN1")
   Err.Raise gErrhandler.LastErrNo, "Check_JN1", gErrhandler.LastErrMsg
End Function

Private Sub txtTimesNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTimesNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCode_Change()
On Error GoTo ErrHandle


txtDescMachType.Text = ""
Call ClearGrid


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCode_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtTypeCode)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtTypeCode.Text) <> "" Then
      If Not Check_Type_machine(Trim$(txtTypeCode.Text), "รหัสเครื่องจักรกล") Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Check_Type_machine(ByVal pType As String, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(pType) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   Err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(ByVal sEQ_Type As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescMachType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & " รหัสเครื่องจักรกลที่ระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME_EN")
txtDescMachType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_Change()
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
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
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub CalBugetYear()
On Error GoTo ErrHandle
Dim sYear1 As String, sYear2 As String
Dim sYear3 As String, sYear4 As String
Dim sYear5 As String, sYearCur As String

sYearCur = val(txtYear.Text)
sYear5 = val(txtYear.Text) - 1
sYear4 = val(txtYear.Text) - 2
sYear3 = val(txtYear.Text) - 3
sYear2 = val(txtYear.Text) - 4
sYear1 = val(txtYear.Text) - 5

Call Change_GridHeader(sYear1, sYear2, sYear3, sYear4, sYear5)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CalBugetYear")
   Err.Raise gErrhandler.LastErrNo, "CalBugetYear", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim errcode As Long
ValidateData = False

If Not Validate_Year(txtYear, True) Then
   mLock.UnlockUI
   If txtYear.enabled Then txtYear.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtDocNo1.Text) <> "" Then
   sCode = Trim$(txtDocNo1.Text)
   If Not Check_JN1(errcode, "E", sCode) Then
      mLock.UnlockUI
      If txtDocNo1.enabled Then txtDocNo1.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtTypeCode.Text) <> "" Then
   If Not IsNumeric(txtTypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, lblEq.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
        mLock.UnlockUI
        If txtTypeCode.enabled Then txtTypeCode.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not Check_Type_machine(Trim$(txtTypeCode.Text), lblEq.Caption) Then
      mLock.UnlockUI
      If txtTypeCode.enabled Then txtTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEQ_Type_Code(Trim$(txtTypeCode.Text)) Then
      mLock.UnlockUI
      If txtTypeCode.enabled Then txtTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

If Not CheckOrgFromTo(MskAddress(1).Text, MskAddress(4).Text, lblOrg.Caption & " (จาก)", lblOrg.Caption & " (ถึง)") Then
   Me.enabled = True
   If MskAddress(4).enabled Then MskAddress(4).SetFocus
   GoTo BEFORE_EXIT
End If
   
If MskAddress(1).Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress(1).Text, sOrgCode, sOrgSubCode)
   MskAddress(1).Text = sOrgCode & "-" & sOrgSubCode
   If Not Validate_MskOrgAddress(MskAddress(1), True, lblOrg.Caption & " (จาก)") Then
      mLock.UnlockUI
      If MskAddress(1).enabled Then MskAddress(1).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskAddress(1), lblOrg.Caption & " (จาก)", txtDescAdderss(1)) Then
         mLock.UnlockUI
         If MskAddress(1).enabled Then MskAddress(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If MskAddress(4).Text = gConstOrgAddressFormat Then MskAddress(4).Text = MskAddress(1).Text

If MskAddress(4).Text <> gConstOrgAddressFormat Then
   Call SplitOrg_Code(MskAddress(4).Text, sOrgCode, sOrgSubCode)
   
   MskAddress(4).Text = sOrgCode & "-" & sOrgSubCode
   If Not Validate_MskOrgAddress(MskAddress(4), True, lblOrg.Caption & " (ถึง)") Then
      mLock.UnlockUI
      If MskAddress(4).enabled Then MskAddress(4).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskAddress(4), lblOrg.Caption & " (ถึง)", txtDescAdderss(4)) Then
         mLock.UnlockUI
         If MskAddress(4).enabled Then MskAddress(4).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
End If

If Not OptType(0).value And Not OptType(1).value And Not OptType(2).value Then
   Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประเภท"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   If OptType(0).Visible And OptType(0).enabled Then OptType(0).SetFocus
   GoTo BEFORE_EXIT
End If

If Not Validate_MskMachine(MskMachine, False, "หมายเลขเครื่องจักรกล") Then
   mLock.UnlockUI
   If MskMachine.enabled Then MskMachine.SetFocus
   GoTo BEFORE_EXIT
End If

Call CalBugetYear

ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
If KeyCode = vbKeyReturn Then

   If Trim$(txtYear.Text) <> "" Then
      If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) < 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
      Call CalBugetYear
   End If
   
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
