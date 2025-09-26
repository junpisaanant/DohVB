VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS838 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7320
   ClientLeft      =   1950
   ClientTop       =   1470
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7320
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   570
      Left            =   45
      TabIndex        =   21
      Top             =   6555
      Width           =   11445
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10080
         TabIndex        =   18
         Top             =   45
         Width           =   1335
      End
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   150
         TabIndex        =   27
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6540
      Left            =   45
      TabIndex        =   19
      Top             =   -45
      Width           =   11550
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   2625
         Left            =   180
         TabIndex        =   22
         Top             =   135
         Width           =   11220
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   3585
            Picture         =   "frmEMSS838.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   34
            TabStop         =   0   'False
            Top             =   2200
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   7635
            Picture         =   "frmEMSS838.frx":0700
            Style           =   1  'Graphical
            TabIndex        =   33
            TabStop         =   0   'False
            Top             =   2200
            Width           =   375
         End
         Begin VB.ComboBox cboDis 
            Height          =   315
            Left            =   6330
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   1410
            Width           =   2895
         End
         Begin VB.ComboBox cboPay 
            Height          =   315
            ItemData        =   "frmEMSS838.frx":0E00
            Left            =   6330
            List            =   "frmEMSS838.frx":0E0D
            Style           =   2  'Dropdown List
            TabIndex        =   14
            Top             =   1815
            Width           =   1875
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            ItemData        =   "frmEMSS838.frx":0E2E
            Left            =   2280
            List            =   "frmEMSS838.frx":0E3E
            Style           =   2  'Dropdown List
            TabIndex        =   13
            Top             =   1815
            Width           =   1875
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   7050
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   325
            Index           =   5
            Left            =   3765
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1410
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   4
            Left            =   7050
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10050
            TabIndex        =   15
            Top             =   285
            Width           =   1095
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10050
            TabIndex        =   16
            Top             =   765
            Width           =   1095
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   3015
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   3015
            TabIndex        =   0
            TabStop         =   0   'False
            Top             =   630
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderss 
            Height          =   315
            Left            =   3420
            TabIndex        =   1
            Top             =   630
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtTypeCodeFrom 
            Height          =   315
            Left            =   2280
            TabIndex        =   4
            Top             =   1020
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
         Begin EMS.SmartTextBox txtDescMachTypeFrom 
            Height          =   315
            Left            =   3420
            TabIndex        =   6
            Top             =   1020
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtTypeCodeTo 
            Height          =   315
            Left            =   6330
            TabIndex        =   7
            Top             =   1020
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
         Begin EMS.SmartTextBox txtDescMachTypeTo 
            Height          =   315
            Left            =   7455
            TabIndex        =   9
            Top             =   1020
            Width           =   2505
            _ExtentX        =   4419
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
            Height          =   315
            Left            =   2280
            TabIndex        =   10
            Top             =   1410
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderss2 
            Height          =   315
            Left            =   7455
            TabIndex        =   3
            Top             =   630
            Width           =   2505
            _ExtentX        =   4419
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
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   0
            Left            =   2280
            TabIndex        =   35
            Top             =   2200
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskDate 
            Height          =   315
            Index           =   1
            Left            =   6330
            TabIndex        =   36
            Top             =   2200
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox MskAddress2 
            Height          =   315
            Left            =   6330
            TabIndex        =   39
            Top             =   630
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   2280
            TabIndex        =   41
            Top             =   240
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
         Begin MSMask.MaskEdBox MskAddress 
            Height          =   315
            Left            =   2280
            TabIndex        =   42
            Top             =   630
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtAddress_from 
            Height          =   315
            Left            =   2280
            TabIndex        =   40
            Top             =   630
            Visible         =   0   'False
            Width           =   690
            _ExtentX        =   1217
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
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-26 จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   1050
            TabIndex        =   38
            Top             =   2235
            Width           =   1140
         End
         Begin VB.Label Label19 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   6075
            TabIndex        =   37
            Top             =   2235
            Width           =   180
         End
         Begin VB.Label lblDis 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "โดยวิธี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5805
            TabIndex        =   32
            Top             =   1440
            Width           =   465
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทการจำหน่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4875
            TabIndex        =   31
            Top             =   1845
            Width           =   1395
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะการจำหน่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   885
            TabIndex        =   30
            Top             =   1845
            Width           =   1305
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   29
            Top             =   690
            Width           =   180
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   630
            TabIndex        =   28
            Top             =   1440
            Width           =   1560
         End
         Begin VB.Label lblDescMachTypeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6090
            TabIndex        =   26
            Top             =   1095
            Width           =   180
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ จน.1"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   510
            TabIndex        =   25
            Top             =   285
            Width           =   1680
         End
         Begin VB.Label lblDescMachTypeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   24
            Top             =   1065
            Width           =   2070
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   615
            TabIndex        =   23
            Top             =   690
            Width           =   1575
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   5100
         Left            =   135
         TabIndex        =   20
         Top             =   1395
         Width           =   11310
         Begin GridEX20.GridEX GridEX1 
            Height          =   3450
            Left            =   180
            TabIndex        =   17
            Top             =   1485
            Width           =   10950
            _ExtentX        =   19315
            _ExtentY        =   6085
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
            FormatStyle(1)  =   "frmEMSS838.frx":0E7A
            FormatStyle(2)  =   "frmEMSS838.frx":0FD6
            FormatStyle(3)  =   "frmEMSS838.frx":1086
            FormatStyle(4)  =   "frmEMSS838.frx":113A
            FormatStyle(5)  =   "frmEMSS838.frx":1212
            FormatStyle(6)  =   "frmEMSS838.frx":12CA
            ImageCount      =   0
            PrinterProperties=   "frmEMSS838.frx":13AA
         End
         Begin VB.Shape Shape1 
            BackColor       =   &H00E0E0E0&
            BackStyle       =   1  'Opaque
            BorderColor     =   &H00000000&
            FillColor       =   &H00F6CB8E&
            FillStyle       =   0  'Solid
            Height          =   3660
            Left            =   45
            Top             =   1380
            Width           =   11220
         End
      End
   End
End
Attribute VB_Name = "frmEMSS838"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS838"
Private Const SCREEN_ID = "EMSS838"
Private Const TITLE_NAME = "สืบค้นสถานะการจำหน่ายเครื่องจักรกล "

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Const CONST_COL_COUNT = 14
Const CONST_ORG_NAME = 0
Const CONST_DOH_NO = 1
Const CONST_JN1_DOC_NO = 2
Const CONST_JN1_DOC_DATE = 3
Const CONST_JN2_DOC_NO = 4
Const CONST_JN2_DOC_DATE = 5
Const CONST_OFFICER_DATE = 6
Const CONST_APPROVE_DATE = 7
Const CONST_BUDGET_YEAR_TIMES_NO = 8
Const CONST_DIS_DOC_DATE = 9
Const CONST_P126_DOC_NO = 10
Const CONST_ORG_DIS_NAME = 11
Const CONST_DISPOSAL_METHOD_NAME = 12
Const CONST_REPL_DOH_NO = 13

Const TXT_CBO_APP_ALL = "ทั้งหมด"
Const TXT_CBO_APP_DIS = "ควรจำหน่าย"
Const TXT_CBO_APP_CANCEL = "ควรระงับ"

Const CONST_Y = "Y"
Const CONST_N = "N"

Const TXT_CBO_YEARLY_BET = "ระหว่างปี"
Const TXT_CBO_YEARLY_COV = "ประจำปี"

Const TXT_CBO_PAY_STATUS_APP = "อนุมัติจำหน่ายแล้ว"
Const TXT_CBO_PAY_STATUS_CANCEL = "ระงับจำหน่าย"
Const TXT_CBO_PAY_STATUS_PAY = "จำหน่ายแล้ว"
Const CONST_A = "A"
Const CONST_B = "B"
Const CONST_C = "C"

Private Type TypeDisPosal
   DISPOSAL_METHOD_ID As String
   DISPOSAL_METHOD_NAME As String
End Type

Private mArDisPosal() As TypeDisPosal

Private mEquipTypeFrom As Dictionary
Private mOrgFrom As Dictionary
Private mEquipTypeFromArray() As String
Private mOrgFromArray() As String
Private Const RENDER_OPT_ENG = 0
Private Const RENDER_OPT_ORG = 1

Public Property Get EquipTypeArray() As String()
    EquipTypeArray = mEquipTypeFromArray
End Property

Public Property Get OrgArray() As String()
    OrgArray = mOrgFromArray
End Property

Private Sub cboDis_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboDis_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDis_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboPay_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPay_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboPay_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPay_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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
   Call bSetUI(Initial)
   Call ClearMachine
   cboDis.listindex = 0
   MskDate(0).Text = gConstMskDate
   MskDate(1).Text = gConstMskDate

   Set mEquipTypeFrom = New Dictionary
   ReDim mEquipTypeFromArray(0) As String
   Set mOrgFrom = New Dictionary
   ReDim mOrgFromArray(0) As String
   Call renderSingleIdOrg_From("")
   Call renderSingleIdEquipType_From("")
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClickCalendar(MskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   MskDate(Index).SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle

   If Index = 1 Then
      Call ShowPopUpOrg_Addresss(MskAddress, txtDescAdderss, True)
   ElseIf Index = 2 Then
      Call ShowPopUpOrg_Addresss(MskAddress2, txtDescAdderss2, False)
   ElseIf Index = 3 Then
      Call ShowPopUpMachineType(txtTypeCodeFrom, txtDescMachTypeFrom, True) 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 4 Then
      Call ShowPopUpMachineType(txtTypeCodeTo, txtDescMachTypeTo, False) 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 5 Then
      Call ShowPopUpMachine
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

Private Sub cmdSearch_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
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
   Dim sFormat As String
   separateChar = ""
   sFormat = ""
   If Len(Trim$(txtYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblYear.Caption & " " & txtYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & MskAddress.Text & " " & txtDescAdderss.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss2.Text)) > 0 Then
      pCondition = pCondition & separateChar & " ถึง" & ":" & MskAddress2.Text & " " & txtDescAdderss2.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescAdderss.Text)) = 0 And Len(Trim$(txtDescAdderss2.Text)) = 0 And UBound(mOrgFromArray) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & txtAddress_from.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeFrom.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblDescMachTypeFrom.Caption & ":" & txtTypeCodeFrom.Text & " " & txtDescMachTypeFrom.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeTo.Text)) > 0 Then
      pCondition = pCondition & separateChar & " " & lblDescMachTypeTo.Caption & " " & txtTypeCodeTo.Text & " " & txtDescMachTypeTo.Text
      separateChar = ","
   End If
   If Len(Trim$(txtDescMachTypeFrom.Text)) = 0 And Len(Trim$(txtDescMachTypeTo.Text)) = 0 And UBound(mEquipTypeFromArray) > 0 Then
      pCondition = pCondition & separateChar & lblDescMachTypeFrom.Caption & ":" & txtTypeCodeFrom.Text
      separateChar = ","
   End If
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      sFormat = gConstMachineFormat9
   Else
      sFormat = gConstMachineFormat8
   End If
   If MskMachine.Text <> sFormat Then
      pCondition = pCondition & separateChar & " " & Label12.Caption & " " & MskMachine.Text
      separateChar = ","
   End If

   If cboDis.Text <> "" Then
      pCondition = pCondition & separateChar & " " & lblDis.Caption & " " & cboDis.Text
      separateChar = ","
   End If

   If cboStatus.Text <> "" Then
      pCondition = pCondition & separateChar & " " & Label6.Caption & " " & cboStatus.Text
      separateChar = ","
   End If

   If cboPay.Text <> "" Then
      pCondition = pCondition & separateChar & " " & Label5.Caption & " " & cboPay.Text
   End If
   ctlPrintFile.ReportCondition = pCondition

   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 10
   ctlPrintFile.AdjustFormat = "0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|0.95|"
   ctlPrintFile.HeaderFormat = "^15|^7|^9|^6|^9|^6|^6|^10|^5|^6|^9|^15|^7|^8;"
   ctlPrintFile.DataFormat = "<15|^7|<9|^6|<9|^6|^6|^10|^5|^6|<9|<15|<7|<8;"
   ctlPrintFile.MarginLeft = 400
   ctlPrintFile.MarginRight = 400
   ctlPrintFile.GridData = GridEX1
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

   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing

   Set mEquipTypeFrom = New Dictionary
   ReDim mEquipTypeFromArray(0) As String
   Set mOrgFrom = New Dictionary
   ReDim mOrgFromArray(0) As String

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

   mEquipTypeFromArray = Split("")
   mOrgFromArray = Split("")

   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call bSetUI(Initial)
   Call ClearMachine

   If Not LoadData_DisPosal Then GoTo BEFORE_EXIT
   cboDis.listindex = 0
   MskAddress.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderss.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year

   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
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

Private Function LoadData_DisPosal() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim mServiceName As String, sName As String
   Dim pData() As String
   Dim blnFlag As Boolean  ' check ดูว่า มี record status Y
   Dim i As Long
   LoadData_DisPosal = False
   blnFlag = False
   cboDis.Clear
   sName = "วิธีจำหน่าย"
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   mServiceName = "E8_LstDisposalMethod"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
   If rcode <= 0 Then
      Call GetResMsg(0, "ไม่สามารถแสดงข้อมูล" & vbNewLine & sName & "ได้", mServiceName & " " & gSaSc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
      Call EndProgram
      GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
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
   ReDim mArDisPosal(0) As TypeDisPosal

   For i = 0 To Rowcount - 1
      If i = 0 Then
         ReDim Preserve mArDisPosal(UBound(mArDisPosal) + 1) As TypeDisPosal
         cboDis.AddItem TXT_CBO_APP_ALL, 0
      End If
      
      pData(2) = gSaSc.SASDGetValue(rcode, "STATUS" & "[" & i & "]")
      If Trim$(pData(2)) = "Y" Then
         If i <> 0 And blnFlag Then    'ไม่ใช่ Record แรก
            ReDim Preserve mArDisPosal(UBound(mArDisPosal) + 1) As TypeDisPosal
         End If
         pData(0) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_ID" & "[" & i & "]")
         pData(1) = gSaSc.SASDGetValue(rcode, "DISPOSAL_METHOD_NAME" & "[" & i & "]")
         mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_ID = pData(0)
         mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME = pData(1)
         cboDis.AddItem mArDisPosal(UBound(mArDisPosal)).DISPOSAL_METHOD_NAME, UBound(mArDisPosal)
         blnFlag = True
      End If
   Next

   If Not blnFlag Then
      Call GetResMsg(0, "ข้อมูล" & sName & "ทั้งหมดถูกยกเลิก", , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If

   LoadData_DisPosal = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_DisPosal")
   Err.Raise gErrhandler.LastErrNo, "LoadData_DisPosal", gErrhandler.LastErrMsg
End Function

Private Sub InitialGrid()
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   Dim nRows As Long

   'GridEX1.เครื่องตัดหญ้าแบบสะพาย
   Dim colNew As JSColumn
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(GridEX1, False, True, True)
   m_TotalWidth = 21
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ จน.1", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ จน.1", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จน. 2", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ จน.2", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พิจารณาเสนอ/วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อนุมัติ/วันที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ครั้งที่อนุมัติ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จำหน่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯที่จำหน่าย", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วิธีจำหน่าย", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกลใหม่ที่ทดแทน", 4, jgexAlignLeft)
   Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(GridEX1, mCArray, , False)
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

Private Sub MskAddress_Change()
On Error GoTo ErrHandle

   txtDescAdderss.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
   Err.Raise gErrhandler.LastErrNo, "MskAddress_Change", gErrhandler.LastErrMsg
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
      If Not GetOrg_ID(MskAddress, "หน่วยงาน", txtDescAdderss) Then GoTo BEFORE_EXIT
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

Private Sub MskAddress2_Change()
On Error GoTo ErrHandle

txtDescAdderss2.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub MskAddress2_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskAddress2)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddress2_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddress2.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddress2, "หน่วยงาน", txtDescAdderss2) Then GoTo BEFORE_EXIT
   End If
End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddress2_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDate_Change(Index As Integer)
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

Private Sub OptFlag_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optFlag_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtDescMachTypeFrom.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtTypeCodeFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sMsgCaption As String

   sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"

   If KeyCode = vbKeyReturn Then
      If Trim$(txtTypeCodeFrom.Text) <> "" Then
         If Not Check_Type_machine(txtTypeCodeFrom.Text, sMsgCaption) Then GoTo BEFORE_EXIT
         If Not GetEQ_Type_Code(txtTypeCodeFrom, txtDescMachTypeFrom, sMsgCaption) Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeTo_Change()
On Error GoTo ErrHandle

   txtDescMachTypeTo.Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeTo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtTypeCodeTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sMsgCaption As String

   sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"

   If KeyCode = vbKeyReturn Then
      If Trim$(txtTypeCodeTo.Text) <> "" Then
         If Not Check_Type_machine(txtTypeCodeTo.Text, sMsgCaption) Then GoTo BEFORE_EXIT
         If Not GetEQ_Type_Code(txtTypeCodeTo, txtDescMachTypeTo, sMsgCaption) Then GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox, bFrom As Boolean)
On Error GoTo ErrHandle
   Dim sOrgCode As String
   Dim sOrgSubCode As String
   If bFrom Then
      Dim frmFrom As frmEMSS815_1
      Set frmFrom = New frmEMSS815_1

      frmFrom.gAMPHUR_LEVEL = "Y"
      frmFrom.gService_Type = gUser.Org_Level
      frmFrom.gService_Option = gOrgIntType.Internal
      frmFrom.gWITH_IN_ORG_LOGIN = FLAG_N
      frmFrom.gINCLUDE_SUB_ORG = FLAG_Y
      frmFrom.gCase = gConstCaseE8_EMSS805
      frmFrom.gSCREEN_ID = "EMSS815_1"
      frmFrom.gTITLE_NAME = "ค้นหาหน่วยงาน"
      frmFrom.selectedCode = mOrgFrom
      frmFrom.show vbModal
      If Not frmFrom.SelectCancel Then
         Call ClearGrid
         Set mOrgFrom = frmFrom.selectedCode
         mOrgFromArray = frmFrom.selectedCodeArray
         Call renderTxtId(mOrgFrom, RENDER_OPT_ORG)
         txtDesc.Text = frmFrom.gOrg_Name
         mLock.UnlockUI
      End If

      Unload frmFrom
   Else
      Dim frmTo As frmEMSS815
      Set frmTo = New frmEMSS815
   
      frmTo.gAMPHUR_LEVEL = "Y"
      frmTo.gService_Type = gUser.Org_Level
      frmTo.gService_Option = gOrgIntType.Internal
      frmTo.gWITH_IN_ORG_LOGIN = FLAG_N
      frmTo.gINCLUDE_SUB_ORG = FLAG_Y
      frmTo.gCase = gConstCaseE8_EMSS805
      frmTo.gSCREEN_ID = "EMSS815"
      frmTo.gTITLE_NAME = "ค้นหาหน่วยงาน"
      frmTo.show vbModal
      If Not frmTo.SelectCancel Then
         sOrgCode = frmTo.gORG_CODE
         sOrgSubCode = frmTo.gORG_SUBCODE
         sOrgCode = sOrgCode & "-" & sOrgSubCode
         mskAd.Text = sOrgCode
         mskAd.tag = frmTo.gORG_ID
         txtDesc.Text = frmTo.gOrg_Name
         mLock.UnlockUI
         If mskAd.enabled Then mskAd.SetFocus
      End If
   
      Unload frmTo
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpMachineType(typeCode As SmartTextBox, typeDesc As SmartTextBox, bFrom As Boolean)
On Error GoTo ErrHandle
   Dim t As SmartTextBox
   Set t = typeCode
   If bFrom Then
      Dim frmFrom As frmEMSS814_1 'ค้นรหัสประเภท
      Set frmFrom = New frmEMSS814_1
      frmFrom.gCase = gConstCaseTYPE_MACHINE
      frmFrom.gSCREEN_ID = "EMSS814_1"
      frmFrom.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
      frmFrom.selectedCode = mEquipTypeFrom
      Load frmFrom
      If frmFrom.gLoadForm Then
         frmFrom.show vbModal
         If frmFrom.gConfirm Then
            Call ClearGrid
            Set mEquipTypeFrom = frmFrom.selectedCode
            mEquipTypeFromArray = frmFrom.selectedCodeArray
            Call renderTxtId(mEquipTypeFrom, RENDER_OPT_ENG)

            typeDesc.Text = frmFrom.gEQ_TYPE_NAME
         End If
      End If

      Unload frmFrom
   Else
      Dim frmTo As frmEMSS814 'ค้นรหัสประเภท
      Set frmTo = New frmEMSS814
      frmTo.gCase = gConstCaseTYPE_MACHINE
      frmTo.gSCREEN_ID = "EMSS814"
      frmTo.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
      Load frmTo
      If frmTo.gLoadForm Then
         frmTo.show vbModal
         If frmTo.gConfirm Then
            typeCode.Text = frmTo.gEQ_TYPE_CODE
            typeDesc.Text = frmTo.gEQ_TYPE_NAME
         End If
      End If
      Unload frmTo
      mLock.UnlockUI
      'If typeCode.Enabled Then typeCode.SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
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

Private Sub ClearTextBox()
On Error GoTo ErrHandle
   Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next

   MskAddress.Text = gConstOrgAddressFormat
   MskAddress2.Text = gConstOrgAddressFormat
'   cboApprove.Text = TXT_CBO_APP_ALL
   cboStatus.Text = TXT_CBO_APP_ALL
   cboPay.Text = TXT_CBO_APP_ALL
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim sOrgCode As String, sOrgSubCode As String
   Dim sOrgCode2 As String, sOrgSubCode2 As String
   Dim sCode As String
   Dim Index As Long
   Dim sMsg As String
   Dim ErrCode As Long
   Dim sTempDate1 As String
   Dim sTempDate2 As String
   Dim i As Long

   ValidateData = False

   If Not Validate_Year(txtYear, False) Then
      mLock.UnlockUI
      If txtYear.enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

   If UBound(mOrgFromArray) > 0 Then
      i = 0

      For i = LBound(mOrgFromArray) To UBound(mOrgFromArray)
         Dim orgFrom As String
         orgFrom = mOrgFromArray(i)

         If Not Validate_MskOrgAddressS(orgFrom, True, "รหัสศูนย์เครื่องจักรกล จาก") Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
            Exit For
         End If
      Next i
   Else
      If MskAddress.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(MskAddress.Text, sOrgCode, sOrgSubCode)
         MskAddress.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(MskAddress, True, "หน่วยงาน") Then
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(MskAddress, "หน่วยงาน", txtDescAdderss) Then
               mLock.UnlockUI
               If MskAddress.enabled Then MskAddress.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If MskAddress2.Text = gConstOrgAddressFormat Then
            MskAddress2.Text = MskAddress.Text
            txtDescAdderss2.Text = txtDescAdderss.Text
         End If
      End If
   
      If MskAddress2.Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(MskAddress2.Text, sOrgCode2, sOrgSubCode2)
         MskAddress2.Text = sOrgCode2 & "-" & sOrgSubCode2
         If Not Validate_MskOrgAddress(MskAddress2, True, "หน่วยงาน") Then
            mLock.UnlockUI
            If MskAddress2.enabled Then MskAddress2.SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(MskAddress2, "หน่วยงาน", txtDescAdderss2) Then
               mLock.UnlockUI
               If MskAddress2.enabled Then MskAddress2.SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If MskAddress.Text = gConstOrgAddressFormat Then
            Call GetResMsg(0, "กรุณากรอกรหัสหน่วยงาน จาก", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         End If
         
         If val(Replace(MskAddress.Text, "-", "")) > val(Replace(MskAddress2.Text, "-", "")) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสหน่วยงาน จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If MskAddress.enabled Then MskAddress.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtTypeCodeFrom.Text) = "" And Trim$(txtTypeCodeTo.Text) = "" Then GoTo STEP_MACHINE


   sMsg = "รหัสประเภทเครื่องจักรกล จาก"
   If UBound(mEquipTypeFromArray) > 0 Then
      i = 0

      For i = LBound(mEquipTypeFromArray) To UBound(mEquipTypeFromArray)
         Dim equipTypeFrom As String
         equipTypeFrom = mEquipTypeFromArray(i)

         If Not validateEquipTypeCodes(equipTypeFrom, sMsg) Then
            mLock.UnlockUI
            If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
            GoTo BEFORE_EXIT
            Exit For
         End If
      Next i
   Else
      If Not Validate_EQ_TypeCode(txtTypeCodeFrom, txtDescMachTypeFrom, sMsg) Then
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If

      sMsg = "รหัสประเภทเครื่องจักรกล ถึง"
      If Trim$(txtTypeCodeTo.Text) = "" Then
         txtTypeCodeTo.Text = txtTypeCodeFrom.Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
         txtDescMachTypeTo.Text = txtDescMachTypeFrom.Text
         GoTo STEP_OUT_EQ_TYPE
      End If
      
      If Not Validate_EQ_TypeCode(txtTypeCodeTo, txtDescMachTypeTo, sMsg) Then
         mLock.UnlockUI
         If txtTypeCodeTo.enabled Then txtTypeCodeTo.SetFocus
         GoTo BEFORE_EXIT
      End If
      
STEP_OUT_EQ_TYPE:
      If val(Replace(Replace(txtTypeCodeFrom.Text, "-", ""), "_", "")) > val(Replace(Replace(txtTypeCodeTo.Text, "-", ""), "_", "")) Then
         Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtTypeCodeFrom.enabled Then txtTypeCodeFrom.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

STEP_MACHINE:
   If Not Validate_MskMachine(MskMachine, False, "หมายเลขเครื่องจักรกล") Then
      mLock.UnlockUI
      If MskMachine.enabled Then MskMachine.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(MskDate(0).Text, False, , "วันที่ พ.1-26 จาก", , False) Then
      mLock.UnlockUI
      If MskDate(0).enabled Then MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(MskDate(1).Text, False, , "วันที่ พ.1-26 ถึง", , False) Then
      mLock.UnlockUI
      If MskDate(1).enabled Then MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If MskDate(0).Text <> gConstMskDate And MskDate(1).Text = gConstMskDate Then
      MskDate(1).Text = MskDate(0).Text
   End If

   If MskDate(1).Text <> gConstMskDate And MskDate(0).Text = gConstMskDate Then
      MskDate(0).Text = MskDate(1).Text
   End If
   
   If MskDate(0).Text <> gConstMskDate And MskDate(1).Text <> gConstMskDate Then

      sTempDate1 = DateDMY2YMD(MskDate(1).Text)
      sTempDate1 = Replace(sTempDate1, "-", "")

      sTempDate2 = DateDMY2YMD(MskDate(0).Text)
      sTempDate2 = Replace(sTempDate2, "-", "")
      If val(sTempDate2) > val(sTempDate1) Then

         Call GetResMsg(0, "วันที่ พ.1-26 จาก ต้องไม่มากกว่า วันที่ พ.1-26 ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If MskDate(0).enabled Then MskDate(0).SetFocus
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

Public Function Validate_MskOrgAddressS(ByVal orgFullCode As String, Optional isRequired As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
   Dim isCodeEQFormat As Boolean
   Validate_MskOrgAddressS = False

   isCodeEQFormat = orgFullCode = gConstOrgAddressFormat

   If isCodeEQFormat Then
      If isRequired Then
         Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      Else
         Validate_MskOrgAddressS = True
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(Replace(Replace(orgFullCode, "-", ""), "_", "")) < 5 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      Validate_MskOrgAddressS = True
   End If

BEFORE_EXIT:
    Exit Function
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "Validate_MskOrgAddress")
    Err.Raise gErrhandler.LastErrNo, "Validate_MskOrgAddress", gErrhandler.LastErrMsg
End Function

Private Function Validate_EQ_TypeCode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Validate_EQ_TypeCode = False

   If Not isRequire Then
      If Trim$(txtEQ_TypeCode.Text) = "" Then
         Validate_EQ_TypeCode = True
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      If Not IsNumeric(txtEQ_TypeCode.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
         GoTo BEFORE_EXIT
      End If
   End If

   If Not Check_Type_machine(txtEQ_TypeCode.Text, pCation) Then
      GoTo BEFORE_EXIT
   Else
      If Not GetEQ_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_EQ_TypeCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   Err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Private Function validateEquipTypeCodes(ByVal pEquipTypeId As String, ByRef pDetail As String) As Boolean
On Error GoTo ErrHandle

   validateEquipTypeCodes = False
   If Trim$(pEquipTypeId) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, pDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   End If

    If Not IsNumeric(Trim$(pEquipTypeId)) Or Len(Trim$(pEquipTypeId)) <> 2 Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
    End If
   
   validateEquipTypeCodes = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateEquipTypeCodes")
   Err.Raise gErrhandler.LastErrNo, "validateEquipTypeCodes", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim sEQ_Type As String
   Dim pData(1) As String
   Dim mServiceName As String
   GetEQ_Type_Code = False

   sEQ_Type = Trim$(txtEqType.Text)

   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

   mServiceName = "E1_GetEquipType"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_DATA_NOT_FOUND Then
      txtDescEqType.Text = ""
      Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   pData(0) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
   pData(1) = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME_EN")
   txtDescEqType.Text = pData(0)

   GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   Err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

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

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle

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

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, ByVal txtDesc As SmartTextBox) As Boolean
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
   txtDesc.Text = pData(1)

   GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function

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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim lngRowCount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   Dim in_SERVICE_OPTION As String
   Dim in_DOC_NO As String
   Dim in_ORG_CODE_SCODE_FROM As String
   Dim in_ORG_CODE_SCODE_TO As String
   Dim in_ORG_CODE_LT As String
   Dim in_BUDGET_YEAR As String
   Dim in_Org_ID As String
   Dim in_EQ_TYPE_CODE_FROM As String
   Dim in_EQ_TYPE_CODE_TO As String
   Dim in_EQ_TYPE_CODE_LT As String
   Dim in_FLAG_EXCEED As String
   Dim in_DOH_NO As String
   Dim in_FLAG_OFFICE_AFT As String
   Dim in_FLAG_YEARLY As String
   Dim in_DISPOSAL_STATUS As String
   Dim in_DISPOSAL_METHOD_ID As String
   Dim in_P126_CREATE_DATE_FR As String
   Dim in_P126_CREATE_DATE_TO As String

   Dim out_DISPOSAL_METHOD_NAME As String
   Dim out_ORG_CODE_SCODE As String
   Dim out_ORG_NAME As String
   Dim out_DOH_NO As String
   Dim out_EQUIP_NAME As String
   Dim out_JN1_DOC_NO As String
   Dim out_JN1_DOC_DATE As String
   Dim out_JN2_DOC_NO As String
   Dim out_JN2_DOC_DATE As String
   Dim out_FLAG_OFFICER_DISPOSAL As String
   Dim out_OFFICER_DATE As String
   Dim out_FLAG_APPROVE As String
   Dim out_DISPOSAL_TYPE As String
   Dim out_APPROVE_DATE As String
   Dim out_DIS_DOC_DATE As String
   Dim out_P126_DOC_NO As String
   Dim out_ORG_DIS_CODE_SCODE As String
   Dim out_ORG_DIS_NAME As String
   Dim out_BUDGET_YEAR As String
   Dim out_TIMES_NO As String

   Dim out_REPL_DOH_NO As String

   Dim lng_DISPOSAL_METHOD_NAME As Long
   Dim lng_ORG_CODE_SCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_DOH_NO As Long
   Dim lng_EQUIP_NAME As Long
   Dim lng_JN1_DOC_NO As Long
   Dim lng_JN1_DOC_DATE As Long
   Dim lng_JN2_DOC_NO As Long
   Dim lng_JN2_DOC_DATE As Long
   Dim lng_FLAG_OFFICER_DISPOSAL As Long
   Dim lng_OFFICER_DATE As Long
   Dim lng_FLAG_APPROVE As Long
   Dim lng_DISPOSAL_TYPE As Long
   Dim lng_APPROVE_DATE As Long
   Dim lng_DIS_DOC_DATE As Long
   Dim lng_P126_DOC_NO As Long
   Dim lng_ORG_DIS_CODE_SCODE As Long
   Dim lng_ORG_DIS_NAME As Long
   Dim lng_BUDGET_YEAR As Long
   Dim lng_TIMES_NO As Long
   Dim lng_REPL_DOH_NO As Long
   Dim sTemp As String
   Dim mServiceName As String
   Dim blnEOF As Boolean
   Dim sSplit As Variant
   Dim blnFlagOverLimitRows As Boolean
   Dim AppFlag As String

   LoadData = False
   mCArray.Clear

   in_SERVICE_OPTION = "1"
   in_BUDGET_YEAR = Trim$(txtYear.Text)
   If UBound(mOrgFromArray) > 0 Then
      in_ORG_CODE_SCODE_FROM = ""
      in_ORG_CODE_SCODE_TO = ""
      in_ORG_CODE_LT = Replace$(Join(mOrgFromArray, "|"), "-", "")
   Else
      If MskAddress.Text <> gConstOrgAddressFormat Then
         in_ORG_CODE_SCODE_FROM = Trim$(Replace(MskAddress.Text, "-", ""))
         in_ORG_CODE_SCODE_TO = Trim$(Replace(MskAddress2.Text, "-", ""))
      End If
      in_ORG_CODE_LT = ""
   End If

   If Trim$(txtTypeCodeFrom.Text) <> "" Then
      in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
      in_EQ_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
   End If

   If UBound(mEquipTypeFromArray) > 0 Then
      in_EQ_TYPE_CODE_FROM = ""
      in_EQ_TYPE_CODE_TO = ""
      in_EQ_TYPE_CODE_LT = Join(mEquipTypeFromArray, "|")
   Else
      in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCodeFrom.Text)
      in_EQ_TYPE_CODE_TO = Trim$(txtTypeCodeTo.Text)
      in_EQ_TYPE_CODE_LT = ""
   End If

   in_DOH_NO = Replace$(Format_Machine(MskMachine.Text, False), "_", "")

   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

   If cboDis.Text <> "" And cboDis.Text <> TXT_CBO_APP_ALL Then
      in_DISPOSAL_METHOD_ID = Trim$(mArDisPosal(cboDis.listindex).DISPOSAL_METHOD_ID)
      If Not SASDAddVar(gSaSc, pSASD, "DISPOSAL_METHOD_ID", in_DISPOSAL_METHOD_ID) Then GoTo BEFORE_EXIT
   End If

   If in_DOC_NO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOC_NO", in_DOC_NO) Then GoTo BEFORE_EXIT
   End If

   If in_ORG_CODE_SCODE_FROM <> "" And in_ORG_CODE_SCODE_TO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE", in_ORG_CODE_SCODE_FROM) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", in_ORG_CODE_SCODE_TO) Then GoTo BEFORE_EXIT
   End If

   If in_ORG_CODE_LT <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "ORG_CODE_LT", in_ORG_CODE_LT) Then GoTo BEFORE_EXIT
   End If

   If in_EQ_TYPE_CODE_FROM <> "" And in_EQ_TYPE_CODE_TO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", in_EQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", in_EQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If in_EQ_TYPE_CODE_LT <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_LT", in_EQ_TYPE_CODE_LT) Then GoTo BEFORE_EXIT
   End If

   If in_DOH_NO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "DOH_NO", in_DOH_NO) Then GoTo BEFORE_EXIT
   End If

   If in_FLAG_EXCEED <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_EXCEED", in_FLAG_EXCEED) Then GoTo BEFORE_EXIT
   End If

'   If cboApprove.Text <> "" Then
'      If (Trim(cboApprove.Text) <> TXT_CBO_APP_ALL) Then
'         If (Trim(cboApprove.Text) = TXT_CBO_APP_CANCEL) Then
'            in_FLAG_OFFICE_AFT = CONST_N
'         Else
'             in_FLAG_OFFICE_AFT = CONST_Y
'         End If
'         If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_OFFICE_AFT", in_FLAG_OFFICE_AFT) Then GoTo BEFORE_EXIT
'      End If
'   End If

   If cboStatus.Text <> "" Then
      If (Trim(cboStatus.Text) <> TXT_CBO_APP_ALL) Then
         If (Trim(cboStatus.Text) = TXT_CBO_PAY_STATUS_APP) Then
            in_DISPOSAL_STATUS = CONST_A
         ElseIf (Trim(cboStatus.Text) = TXT_CBO_PAY_STATUS_CANCEL) Then
            in_DISPOSAL_STATUS = CONST_B
         Else
            in_DISPOSAL_STATUS = CONST_C
         End If
         If Not modUtil.SASDAddVar(gSaSc, pSASD, "DISPOSAL_STATUS", in_DISPOSAL_STATUS) Then GoTo BEFORE_EXIT
      End If
   End If

   If cboPay.Text <> "" Then
      If (Trim(cboPay.Text) <> TXT_CBO_APP_ALL) Then
         If (Trim(cboPay.Text) = TXT_CBO_YEARLY_BET) Then
            in_FLAG_YEARLY = CONST_N
         Else
            in_FLAG_YEARLY = CONST_Y
         End If
         If Not modUtil.SASDAddVar(gSaSc, pSASD, "FLAG_YEARLY", in_FLAG_YEARLY) Then GoTo BEFORE_EXIT
      End If
   End If

   in_P126_CREATE_DATE_FR = ""
   If MskDate(0).Text <> gConstMskDate Then in_P126_CREATE_DATE_FR = DateDMY2YMD(MskDate(0).Text)
   in_P126_CREATE_DATE_TO = ""
   If MskDate(1).Text <> gConstMskDate Then in_P126_CREATE_DATE_TO = DateDMY2YMD(MskDate(1).Text)

   If in_P126_CREATE_DATE_FR <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_CREATE_DATE_FR", in_P126_CREATE_DATE_FR) Then GoTo BEFORE_EXIT
   End If

   If in_P126_CREATE_DATE_TO <> "" Then
      If Not modUtil.SASDAddVar(gSaSc, pSASD, "P126_CREATE_DATE_TO", in_P126_CREATE_DATE_TO) Then GoTo BEFORE_EXIT
   End If

   mServiceName = "E8_SrhEQStatusDis"
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, RET_CODE)
   
   If val(sData) = RET_DATA_NOT_FOUND Then
      mCGridEx.Rebind
      Call GetResMsg(0, GetMsg(No_Data_Found, ""), , vbInformation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
      sData = gSaSc.SASDGetValue(rcode, RET_MSG)
      Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
      GoTo BEFORE_EXIT
   End If

   out_DISPOSAL_METHOD_NAME = SASDGetValue(gSaSc, rcode, "DISPOSAL_METHOD_NAME")
   out_ORG_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_CODE_SCODE")
   out_ORG_NAME = SASDGetValue(gSaSc, rcode, "ORG_NAME")
   out_DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   out_EQUIP_NAME = SASDGetValue(gSaSc, rcode, "EQUIP_NAME")
   out_JN1_DOC_NO = SASDGetValue(gSaSc, rcode, "JN1_DOC_NO")
   out_JN1_DOC_DATE = SASDGetValue(gSaSc, rcode, "JN1_DOC_DATE")
   out_JN2_DOC_NO = SASDGetValue(gSaSc, rcode, "JN2_DOC_NO")
   out_JN2_DOC_DATE = SASDGetValue(gSaSc, rcode, "JN2_DOC_DATE")
   out_FLAG_OFFICER_DISPOSAL = SASDGetValue(gSaSc, rcode, "FLAG_OFFICER_DISPOSAL")
   out_OFFICER_DATE = SASDGetValue(gSaSc, rcode, "OFFICER_DATE")
   out_FLAG_APPROVE = SASDGetValue(gSaSc, rcode, "FLAG_APPROVE")
   out_DISPOSAL_TYPE = SASDGetValue(gSaSc, rcode, "DISPOSAL_TYPE")
   out_APPROVE_DATE = SASDGetValue(gSaSc, rcode, "APPROVE_DATE")
   out_DIS_DOC_DATE = SASDGetValue(gSaSc, rcode, "DIS_DOC_DATE")
   out_P126_DOC_NO = SASDGetValue(gSaSc, rcode, "P126_DOC_NO")
   out_ORG_DIS_CODE_SCODE = SASDGetValue(gSaSc, rcode, "ORG_DIS_CODE_SCODE")
   out_ORG_DIS_NAME = SASDGetValue(gSaSc, rcode, "ORG_DIS_NAME")
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_TIMES_NO = SASDGetValue(gSaSc, rcode, "TIMES_NO")
   out_REPL_DOH_NO = SASDGetValue(gSaSc, rcode, "REPL_DOH_NO")

   lngRowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(CONST_COL_COUNT - 1) As String
   lng_DISPOSAL_METHOD_NAME = 1
   lng_ORG_CODE_SCODE = 1
   lng_ORG_NAME = 1
   lng_DOH_NO = 1
   lng_EQUIP_NAME = 1
   lng_JN1_DOC_NO = 1
   lng_JN1_DOC_DATE = 1
   lng_JN2_DOC_NO = 1
   lng_JN2_DOC_DATE = 1
   lng_FLAG_OFFICER_DISPOSAL = 1
   lng_OFFICER_DATE = 1
   lng_FLAG_APPROVE = 1
   lng_DISPOSAL_TYPE = 1
   lng_APPROVE_DATE = 1
   lng_DIS_DOC_DATE = 1
   lng_P126_DOC_NO = 1
   lng_ORG_DIS_CODE_SCODE = 1
   lng_ORG_DIS_NAME = 1
   lng_BUDGET_YEAR = 1
   lng_TIMES_NO = 1
   lng_REPL_DOH_NO = 1

   For i = 1 To lngRowCount
      pData(CONST_ORG_NAME) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
      sTemp = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      If pData(CONST_ORG_NAME) <> "" Then
         pData(CONST_ORG_NAME) = Format_OrgAddress(pData(CONST_ORG_NAME), True)
         pData(CONST_ORG_NAME) = pData(CONST_ORG_NAME) & " : " & sTemp
      End If
      pData(CONST_DISPOSAL_METHOD_NAME) = Trim$(GetParam(out_DISPOSAL_METHOD_NAME, lng_DISPOSAL_METHOD_NAME, blnEOF))
      pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
      If pData(CONST_DOH_NO) <> "" Then
         pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
      End If
      pData(CONST_JN1_DOC_NO) = Trim$(GetParam(out_JN1_DOC_NO, lng_JN1_DOC_NO, blnEOF))
      pData(CONST_JN1_DOC_DATE) = Trim$(GetParam(out_JN1_DOC_DATE, lng_JN1_DOC_DATE, blnEOF))

      If pData(CONST_JN1_DOC_DATE) <> "" Then
         pData(CONST_JN1_DOC_DATE) = ThaiDate(pData(CONST_JN1_DOC_DATE), True)
      End If
      pData(CONST_JN2_DOC_NO) = Trim$(GetParam(out_JN2_DOC_NO, lng_JN2_DOC_NO, blnEOF))
      pData(CONST_JN2_DOC_DATE) = Trim$(GetParam(out_JN2_DOC_DATE, lng_JN2_DOC_DATE, blnEOF))
      If pData(CONST_JN2_DOC_DATE) <> "" Then
         pData(CONST_JN2_DOC_DATE) = ThaiDate(pData(CONST_JN2_DOC_DATE), True)
      End If
      pData(CONST_OFFICER_DATE) = Trim$(GetParam(out_OFFICER_DATE, lng_OFFICER_DATE, blnEOF))
      If pData(CONST_OFFICER_DATE) <> "" Then
         pData(CONST_OFFICER_DATE) = ThaiDate(pData(CONST_OFFICER_DATE), True)
      End If
      pData(CONST_APPROVE_DATE) = Trim$(GetParam(out_APPROVE_DATE, lng_APPROVE_DATE, blnEOF))

      If pData(CONST_APPROVE_DATE) <> "" Then
         pData(CONST_APPROVE_DATE) = ThaiDate(pData(CONST_APPROVE_DATE), True)
      End If

      AppFlag = GetParam(out_DISPOSAL_TYPE, lng_DISPOSAL_TYPE, blnEOF)
      If pData(CONST_APPROVE_DATE) <> "" Then
      Select Case AppFlag
         Case "1", "2"
            pData(CONST_APPROVE_DATE) = "จำหน่าย:" & pData(CONST_APPROVE_DATE)
            If GetParam(out_FLAG_APPROVE, lng_FLAG_APPROVE, blnEOF) = FLAG_N Then
               pData(CONST_APPROVE_DATE) = pData(CONST_APPROVE_DATE) & " (ไม่อนุมัติ)"
            End If
         Case "3"
            pData(CONST_APPROVE_DATE) = "ระงับ:" & pData(CONST_APPROVE_DATE)
         Case Else
            pData(CONST_APPROVE_DATE) = AppFlag & ":" & pData(CONST_APPROVE_DATE)
      End Select
      End If

      pData(CONST_BUDGET_YEAR_TIMES_NO) = Trim$(GetParam(out_TIMES_NO, lng_TIMES_NO, blnEOF))
      sTemp = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      If pData(CONST_BUDGET_YEAR_TIMES_NO) <> "" Then
         pData(CONST_BUDGET_YEAR_TIMES_NO) = pData(CONST_BUDGET_YEAR_TIMES_NO) & "/" & sTemp
      End If

      pData(CONST_DIS_DOC_DATE) = Trim$(GetParam(out_DIS_DOC_DATE, lng_DIS_DOC_DATE, blnEOF))
      If pData(CONST_DIS_DOC_DATE) <> "" Then
         pData(CONST_DIS_DOC_DATE) = ThaiDate(pData(CONST_DIS_DOC_DATE), True)
      End If

      pData(CONST_P126_DOC_NO) = Trim$(GetParam(out_P126_DOC_NO, lng_P126_DOC_NO, blnEOF))

      pData(CONST_ORG_DIS_NAME) = Trim$(GetParam(out_ORG_DIS_CODE_SCODE, lng_ORG_DIS_CODE_SCODE, blnEOF))
      sTemp = Trim$(GetParam(out_ORG_DIS_NAME, lng_ORG_DIS_NAME, blnEOF))
      If pData(CONST_ORG_DIS_NAME) <> "" Then
         pData(CONST_ORG_DIS_NAME) = Format_OrgAddress(pData(CONST_ORG_DIS_NAME), True)
         pData(CONST_ORG_DIS_NAME) = pData(CONST_ORG_DIS_NAME) & " : " & sTemp
      End If

      pData(CONST_REPL_DOH_NO) = Trim$(GetParam(out_REPL_DOH_NO, lng_REPL_DOH_NO, blnEOF))
      If pData(CONST_REPL_DOH_NO) <> "" Then
         pData(CONST_REPL_DOH_NO) = Format_Machine(pData(CONST_REPL_DOH_NO), True)
      End If

      mCArray.Add pData
   Next
   mCGridEx.Rebind
   If blnFlagOverLimitRows Then
      'Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Record]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
      Call ShowMsgOverLimitRows(gSaSc, lngRowCount)
   End If

   LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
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

Private Sub renderSingleIdEquipType_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

   Const txtTypeCode_From_WIDTH As Long = 690
   Const txtTypeCode_From_LEFT As Long = 2280
   Const txtTypeCode_From_cmdFind_in_GAP = 45
   Const txtTypeCode_From_MAXLENGTH = 2

   txtTypeCodeFrom.Width = txtTypeCode_From_WIDTH
   txtTypeCodeFrom.maxLength = txtTypeCode_From_MAXLENGTH
   txtTypeCodeFrom.alignment = vbCenter
   cmdFind(3).left = txtTypeCode_From_LEFT + txtTypeCode_From_WIDTH + txtTypeCode_From_cmdFind_in_GAP

   txtTypeCodeFrom.enabled = True
   txtDescMachTypeFrom.Visible = True

   lblDescMachTypeTo.Visible = True
   txtTypeCodeTo.Visible = True
   cmdFind(4).Visible = True
   txtDescMachTypeTo.Visible = True
   txtTypeCodeFrom.Text = textToDisplay

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderSingleIdEquipType_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderMultiIdsEquipType_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

   Const txtTypeCode_From_WIDTH As Long = 7255
   Const txtTypeCode_From_LEFT As Long = 2280
   Const txtTypeCode_From_cmdFind_in_GAP = 45
   Const txtTypeCode_From_MAXLENGTH = 108

   txtTypeCodeFrom.Width = txtTypeCode_From_WIDTH
   txtTypeCodeFrom.maxLength = txtTypeCode_From_MAXLENGTH + 3
   txtTypeCodeFrom.alignment = vbLeftJustify
   cmdFind(3).left = txtTypeCode_From_LEFT + txtTypeCode_From_WIDTH + txtTypeCode_From_cmdFind_in_GAP

   txtTypeCodeFrom.enabled = False
   txtDescMachTypeFrom.Visible = False
   lblDescMachTypeTo.Visible = False
   txtTypeCodeTo.Visible = False
   txtTypeCodeTo.Text = ""
   cmdFind(4).Visible = False
   txtDescMachTypeTo.Visible = False
   txtDescMachTypeTo.Text = ""

   If Len(textToDisplay) > txtTypeCode_From_MAXLENGTH Then
      txtTypeCodeFrom.Text = Mid$(textToDisplay, 1, txtTypeCode_From_MAXLENGTH) & "..."
   Else
      txtTypeCodeFrom.Text = textToDisplay
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderMultiIdsEquipType_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub defaultOrg_From(withKeyDownEvent As Boolean)
On Error GoTo ErrHandle
   Dim lockAfter As Boolean
   Call renderSingleIdOrg_From(Format_OrgAddress(gUser.ORG_FULLCODE))
   
   If withKeyDownEvent Then
        lockAfter = Not mLock.LockUI
        mLock.UnlockUI
        Call MskAddress_KeyDown(13, 0)
        If lockAfter Then mLock.LockUI
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "defaultOrg_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderSingleIdOrg_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle
   Const mskOrg_From_WIDTH As Long = 690
   Const mskOrg_From_LEFT As Long = 2280
   Const mskOrg_From_cmdFind_in_GAP = 45
   Const mskOrg_From_MAXLENGTH = 6

   MskAddress.Width = mskOrg_From_WIDTH
   MskAddress.maxLength = mskOrg_From_MAXLENGTH
   txtAddress_from.alignment = vbCenter
   cmdFind(1).left = mskOrg_From_LEFT + mskOrg_From_WIDTH + mskOrg_From_cmdFind_in_GAP
   
   MskAddress.Visible = True
   MskAddress.enabled = True
   txtDescAdderss.Visible = True
   Label1.Visible = True
   MskAddress2.Visible = True
   MskAddress2.enabled = True
   cmdFind(2).Visible = True
   txtDescAdderss2.Visible = True
   
   txtAddress_from.Visible = False
   txtAddress_from.enabled = False
   txtAddress_from.Text = ""
   If textToDisplay <> "" Then
      MskAddress.Text = textToDisplay
   Else
      'Call defaultOrg_From(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderSingleIdOrg_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderMultiIdsOrg_From(ByVal textToDisplay As String)
On Error GoTo ErrHandle

   Const mskOrg_From_WIDTH As Long = 7255
   Const mskOrg_From_LEFT As Long = 2280
   Const mskOrg_From_cmdFind_in_GAP = 45
   Const mskOrg_From_MAXLENGTH = 96

   txtAddress_from.Width = mskOrg_From_WIDTH
   txtAddress_from.maxLength = mskOrg_From_MAXLENGTH + 3
   txtAddress_from.alignment = vbLeftJustify
   cmdFind(1).left = mskOrg_From_LEFT + mskOrg_From_WIDTH + mskOrg_From_cmdFind_in_GAP

   txtAddress_from.Visible = True
   txtAddress_from.enabled = False
   MskAddress.Text = gConstOrgFormat
   MskAddress.Visible = False
   MskAddress.enabled = False
   txtDescAdderss.Visible = False
   Label1.Visible = False
   MskAddress2.Visible = False
   MskAddress2.enabled = False
   MskAddress2.Text = gConstOrgFormat
   cmdFind(2).Visible = False
   txtDescAdderss2.Visible = False
   txtDescAdderss2.Text = ""

   If Len(textToDisplay) > mskOrg_From_MAXLENGTH Then
      txtAddress_from.Text = Mid$(textToDisplay, 1, mskOrg_From_MAXLENGTH) & "..."
   Else
      txtAddress_from.Text = textToDisplay
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderMultiIdsOrg_From")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function dictionaryToArray(ByRef dict As Dictionary) As String()
On Error GoTo ErrHandle
   Dim i As Long
   Dim res() As String
   ReDim res(0 To dict.count - 1) As String

   For i = 0 To dict.count - 1
      res(i) = CStr(dict.Item(dict.keys(i)))
   Next

   dictionaryToArray = res

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dictionaryToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function renderIds(dict As Dictionary) As String
On Error GoTo ErrHandle
   Dim ids As String
   Dim i As Long
   Dim idArr() As String

   If (Not dict Is Nothing) And dict.count > 0 Then
      idArr = dictionaryToArray(dict)
      Call modSort.Sort(idArr, LBound(idArr), UBound(idArr))
      ids = ""
      For i = 0 To UBound(idArr)
         ids = ids & idArr(i)
         If i <> UBound(idArr) Then
            ids = ids & ", "
         End If
      Next

      renderIds = ids
   Else
      renderIds = ""
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "dictionaryToArray")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub renderEquipType(dict As Dictionary)
On Error GoTo ErrHandle
   Dim ids As String
   ids = renderIds(dict)

   If dict.count > 1 Then
      Call renderMultiIdsEquipType_From(ids)
   Else
      Call renderSingleIdEquipType_From(ids)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderEquipType")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderORG(dict As Dictionary)
On Error GoTo ErrHandle
    Dim ids As String
    ids = renderIds(dict)
    
    If dict.count > 1 Then
        Call renderMultiIdsOrg_From(ids)
    Else
        Call renderSingleIdOrg_From(ids)
    End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderORG")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub renderTxtId(keys As Dictionary, render_opt As Long)
On Error GoTo ErrHandle
    
    Select Case (render_opt)
    Case RENDER_OPT_ENG
        Call renderEquipType(keys)
    Case RENDER_OPT_ORG
        Call renderORG(keys)
    End Select
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "renderTxtId")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
