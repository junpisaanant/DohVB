VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS384 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14715
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9375
   ScaleWidth      =   14715
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   90
      TabIndex        =   23
      Top             =   6450
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   873
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Enabled         =   0   'False
      Height          =   300
      Left            =   90
      TabIndex        =   36
      Top             =   6630
      Visible         =   0   'False
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1905
      Left            =   90
      TabIndex        =   25
      Top             =   30
      Width           =   11535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10140
         TabIndex        =   21
         Top             =   630
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10140
         TabIndex        =   20
         Top             =   270
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1695
         Left            =   90
         TabIndex        =   26
         Top             =   180
         Width           =   10035
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2430
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   510
            Width           =   300
         End
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   6660
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   510
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   3000
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   1290
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   4920
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   1290
            Width           =   300
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   6660
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2430
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdMachineID 
            Caption         =   "..."
            Height          =   315
            Left            =   3000
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   900
            Width           =   300
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            ItemData        =   "frmEMSS384.frx":0000
            Left            =   5955
            List            =   "frmEMSS384.frx":000D
            TabIndex        =   19
            Text            =   "cboStatus"
            Top             =   1290
            Width           =   1935
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   6990
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   120
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   0
            Left            =   2760
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   120
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   0
            Left            =   1740
            TabIndex        =   15
            Top             =   1290
            Width           =   1215
            _ExtentX        =   2143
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
            Left            =   3660
            TabIndex        =   17
            Top             =   1290
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEQ_TypeCode 
            Height          =   315
            Index           =   1
            Left            =   5955
            TabIndex        =   9
            Top             =   510
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtEQ_TypeName 
            Height          =   315
            Index           =   1
            Left            =   6990
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   510
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin EMS.SmartTextBox txtEQ_TypeCode 
            Height          =   315
            Index           =   0
            Left            =   1740
            TabIndex        =   6
            Top             =   510
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtEQ_TypeName 
            Height          =   315
            Index           =   0
            Left            =   2760
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   510
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   1740
            TabIndex        =   0
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   1
            Left            =   5955
            TabIndex        =   3
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskMachineID 
            Height          =   315
            Left            =   1740
            TabIndex        =   12
            Top             =   900
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtP6 
            Height          =   315
            Left            =   5955
            TabIndex        =   14
            Top             =   900
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   40
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
            ForeColor       =   -2147483630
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภท เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   390
            TabIndex        =   35
            Top             =   450
            Width           =   1305
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5610
            TabIndex        =   34
            Top             =   540
            Width           =   255
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   1380
            TabIndex        =   33
            Top             =   1350
            Width           =   315
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   3435
            TabIndex        =   32
            Top             =   1350
            Width           =   180
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5610
            TabIndex        =   31
            Top             =   150
            Width           =   255
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   435
            TabIndex        =   30
            Top             =   150
            Width           =   1260
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   60
            TabIndex        =   29
            Top             =   930
            Width           =   1635
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.6-01"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4860
            TabIndex        =   28
            Top             =   930
            Width           =   1005
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   5400
            TabIndex        =   27
            Top             =   1350
            Width           =   465
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10380
      TabIndex        =   24
      Top             =   6480
      Width           =   1185
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4425
      Left            =   90
      TabIndex        =   22
      Top             =   1950
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   7805
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS384.frx":0030
      Column(2)       =   "frmEMSS384.frx":0158
      Column(3)       =   "frmEMSS384.frx":0260
      Column(4)       =   "frmEMSS384.frx":0394
      Column(5)       =   "frmEMSS384.frx":04D0
      Column(6)       =   "frmEMSS384.frx":05F4
      Column(7)       =   "frmEMSS384.frx":073C
      Column(8)       =   "frmEMSS384.frx":0864
      Column(9)       =   "frmEMSS384.frx":0988
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS384.frx":0A7C
      FormatStyle(2)  =   "frmEMSS384.frx":0B5C
      FormatStyle(3)  =   "frmEMSS384.frx":0CB8
      FormatStyle(4)  =   "frmEMSS384.frx":0D68
      FormatStyle(5)  =   "frmEMSS384.frx":0E1C
      FormatStyle(6)  =   "frmEMSS384.frx":0EF4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS384.frx":0FAC
   End
End
Attribute VB_Name = "frmEMSS384"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Const CONST_COL_COUNT_FOR_EXPORT = 19
Private Const CONST_COL_COUNT = 28
Private Const CONST_NO = 0
Private Const CONST_ORG_FULLCODE = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_P6_01_DOC_NO = 3
Private Const CONST_P6_01_DOC_DATE = 4
Private Const CONST_REPAIR_DATE = 5
Private Const CONST_CLOSE_DATE = 6
Private Const CONST_P4_05_DOC_NO = 7
Private Const CONST_P4_05_DOC_DATE = 8
Private Const CONST_P4_05_DOC_STATUS = 9
Private Const CONST_EA2_DOC_NO = 10
Private Const CONST_EA2_DOC_DATE = 11
Private Const CONST_PRICE = 12
Private Const CONST_EA2_DOC_STATUS = 13
Private Const CONST_P1_04_DOC_NO = 14
Private Const CONST_P1_04_DOC_DATE = 15
Private Const CONST_PART_PRICE = 16
Private Const CONST_P1_04_DOC_STATUS = 17
Private Const CONST_ORG_FULLCODE_REPAIR = 18
Private Const CONST_REPAIR_REQ_ID = 19
Private Const CONST_ORG_NAME = 20
Private Const CONST_REPAIR_ORDER_ID = 21
Private Const CONST_SERVICE_PRIVATE_ID = 22
Private Const CONST_EA2_PART_REQ_STATUS = 23
Private Const CONST_PART_REQ_ID = 24
Private Const CONST_P1_04_PART_REQ_DESC = 25
Private Const CONST_P1_04_FLAG_PARTIAL_REC = 26
Private Const CONST_P1_04_FLAG_SAME_ORG = 27

Private Const CONST_O = "ยังไม่ปิดงาน"
Private Const CONST_C = "ปิดงาน"

Private mCArray As CGrdArray
Private mCArrayForExport As CGrdArray
Private mCGridEx As CGridEX

Private mOrgFrom As String
Private mOrgTo As String
Private mTypeFrom As String
Private mTypeTo As String
Private mDateFrom As String
Private mDateTo As String
Private mMskID As String
Private mDocNO As String
Private mDocSTATUS As String
Private mOrgId(1) As String
Private mOrgCode(1) As String
Private mOrgSubCode(1) As String
Private mOrgName(1) As String
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS384"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกลเข้าซ่อม"
Private mLock As clsLockUI

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtOrgName(0).Text = ""
   txtOrgName(1).Text = ""
   txtEQ_TypeCode(0).Text = ""
   txtEQ_TypeCode(1).Text = ""
   mskOrgCode(0).Text = gConstOrgFormat
   mskOrgCode(1).Text = gConstOrgFormat
   txtP6.Text = ""
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mskMachineID.Text = gConstMachineFormat9
   Else
      mskMachineID.Text = gConstMachineFormat8
   End If
 
   Call ClearGrid
   ctlPrintFile.ClearField
   Me.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArrayForExport.Clear
   mCArray.Clear
   mCGridEx.Rebind
   ctlPrintFile.ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEQ_Type_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS814

   Set frm = New frmEMSS814
   frm.gCase = gConstCaseTYPE_MACHINE
   frm.gSCREEN_ID = "EMSS814"
   frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
   Load frm
   If frm.gLoadForm Then
      frm.show vbModal
      If frm.gConfirm Then
         txtEQ_TypeCode(index).Text = frm.gEQ_TYPE_CODE
         txtEQ_TypeName(index).Text = frm.gEQ_TYPE_NAME
      End If
   End If
   Unload frm
   
   Me.Enabled = True
   If txtEQ_TypeCode(index).Enabled Then
      txtEQ_TypeCode(index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEQ_Type_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
   On Error GoTo ErrHandle
   Dim strNo As String
   Dim blnSelect As Boolean
   Dim strID As String
   SelectDOH = False
   frmEMSS_301.gFromSrh = True
   frmEMSS_301.SearchEqStatus = "Y"
   frmEMSS_301.show vbModal
      blnSelect = frmEMSS_301.gConfirm
      strNo = frmEMSS_301.gDOH_NO
      strID = frmEMSS_301.gDOH_ID
   Unload frmEMSS_301

   If Not blnSelect Then
      GoTo BEFORE_EXIT
   End If
   mskMachineID.Text = strNo
   SelectDOH = True
BEFORE_EXIT:

   Me.Enabled = True
   If mskMachineID.Enabled Then
      mskMachineID.SetFocus
   End If
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function
Private Sub cmdOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   If Not frm.SelectCancel Then
      mOrgId(index) = frm.gOrg_ID
      mOrgCode(index) = frm.gOrg_Code
      mOrgSubCode(index) = frm.gORG_SUBCODE
      mskOrgCode(index).Text = mOrgCode(index) & "-" & mOrgSubCode(index)
      mOrgName(index) = frm.gOrg_Name
      txtOrgName(index).Text = mOrgName(index)
   End If
   Unload frm
      
   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      mskOrgCode(index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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

   Dim errcode As Long
   Dim mClsReport As clsReport
   Dim strModelType As String
   Dim strOrg As String
   
   Set mClsReport = New clsRptEMSF394
 
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.CGridArray = mCArray
   Set mClsReport.VSPrinter = frmPreview.mSVSP

'   Call mClsReport.AddParam(mFlagForJobDesc, "FLAG_FOR_JOB_DESC")
   Call mClsReport.AddParam(mDateFrom, "DATE_FORM")
   Call mClsReport.AddParam(mDateTo, "DATE_TO")
   Call mClsReport.AddParam(mOrgFrom, "ORG_FROM")
   Call mClsReport.AddParam(mOrgTo, "ORG_TO")
   Call mClsReport.AddParam(mTypeFrom, "EQ_TYPE_FROM")
   Call mClsReport.AddParam(mTypeTo, "EQ_TYPE_TO")
      
'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
'############# Show Report ################

   Call Openform_Child(frmPreview, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode(0).Text <> gConstOrgAddressFormat And Len(txtOrgName(0).Text) = 0 Then
      If Not GetOrg(0) Then
         Me.Enabled = True
         If mskOrgCode(0).Enabled Then
            mskOrgCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If mskOrgCode(1).Text <> gConstOrgAddressFormat And Len(txtOrgName(1).Text) = 0 Then
      If Not GetOrg(1) Then
         Me.Enabled = True
         If mskOrgCode(1).Enabled Then
            mskOrgCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtEQ_TypeCode(0).Text) > 0 And Len(txtEQ_TypeName(0).Text) = 0 Then
      If Not GetEquipType(0) Then
         Me.Enabled = True
         If txtEQ_TypeName(0).Enabled Then
            txtEQ_TypeName(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtEQ_TypeCode(1).Text) > 0 And Len(txtEQ_TypeName(1).Text) = 0 Then
      If Not GetEquipType(1) Then
         Me.Enabled = True
         If txtEQ_TypeName(1).Enabled Then
            txtEQ_TypeName(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SrhServiceTableStatus Then
      GoTo BEFORE_EXIT
   End If
   
   ctlPrintFile.Enabled = True

   If mCArray.ItemCount > 0 Then
      cmdPrint.Enabled = True
   Else
      cmdPrint.Enabled = False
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

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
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

Private Sub SETUI()
On Error GoTo ErrHandle

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   mskOrgCode(0).Mask = gConstOrgAddressMask
   mskOrgCode(1).Mask = gConstOrgAddressMask
   cboStatus.Clear
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.AddItem CONST_C
   cboStatus.AddItem CONST_O
   cboStatus.listindex = 0
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray
   Set mCArrayForExport = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 3, jgexAlignCenter) 'ORG_NAME ชื่อศูนย์เครื่องจักรกล
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter) 'DOH_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 3, jgexAlignLeft) 'P6_01_DOC_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ พ.6-01", 3, jgexAlignCenter) 'P6_01_DOC_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับรถเข้าซ่อม", 3, jgexAlignCenter) 'REPAIR_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ซ่อมเสร็จ (ปิดงาน)", 3, jgexAlignCenter) 'CLOSE_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-05", 4, jgexAlignLeft) 'P4_05_DOC_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ พ.4-05", 3, jgexAlignCenter) 'P4_05_DOC_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ พ.4-05", 3, jgexAlignCenter) 'P4_05_DOC_STATUS
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ EA2", 4, jgexAlignLeft) 'EA2_DOC_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มงาน", 3, jgexAlignCenter) 'EA2_DOC_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาจ้างซ่อม", 3, jgexAlignRight) 'PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ EA2", 3, jgexAlignCenter) 'EA2_DOC_STATUS
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 4, jgexAlignLeft) 'P1_04_DOC_NO
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ พ.1-04", 3, jgexAlignCenter) 'P1_04_DOC_DATE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาอะไหล่", 3, jgexAlignRight) 'PART_PRICE
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ พ.1-04", 3, jgexAlignCenter) 'P1_04_DOC_STATUS
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลที่ซ่อม", 4, jgexAlignCenter) 'ORG_FULLCODE_REPAIR
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_REQ_ID ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REPAIR_ORDER_ID ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_PRIVATE_ID ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EA2_PART_REQ_STATUS ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_REQ_ID ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "P1_04_PART_REQ_DESC ", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "P1_04_FLAG_PARTIAL_REC", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "P1_04_FLAG_SAME_ORG", 0, jgexAlignLeft, , , False)


   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCArrayForExport.init(CONST_COL_COUNT_FOR_EXPORT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = False
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Dim separateChar As String
   Dim pCondition As String
'   If mCArray.ItemCount = 0 Then
'      GoTo BEFORE_EXIT
'   End If
   
   separateChar = ""
  If Trim$(mOrgFrom) <> gConstOrgAddressFormat Then
      pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล " & mOrgFrom
      If Trim$(mOrgTo) <> gConstOrgAddressFormat Then
         pCondition = pCondition & " ถึง " & mOrgTo
      End If
      separateChar = ", "
   End If
   
   If Len(mTypeFrom) > 0 Then
      pCondition = pCondition & separateChar & "รหัสประเภทเครื่องจักรกล " & mTypeFrom
      If Len(mTypeTo) > 0 Then
         pCondition = pCondition & " ถึง " & mTypeTo
      End If
      separateChar = ", "
   End If
   
   If mMskID <> gConstMachineFormat9 And mMskID <> "" Then
      pCondition = pCondition & separateChar & "หมายเลขเครื่องจักรกล " & mMskID
      separateChar = ", "
   End If
   
   If mDocNO <> "" Then
      pCondition = pCondition & separateChar & "เลขที่ พ.6-08 " & mDocNO
      separateChar = ", "
   End If
   
   If mDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่ " & mDateFrom
      If mDateTo <> gConstMskDate Then
         pCondition = pCondition & " ถึง " & mDateTo
      End If
      separateChar = ", "
   End If
   
   If mDocSTATUS <> "" Then
      pCondition = pCondition & separateChar & "สถานะ " & mDocSTATUS
      separateChar = ", "
   End If
   
   Dim i As Long
   Dim pData(CONST_COL_COUNT_FOR_EXPORT) As String
   
   mCArrayForExport.Clear
   For i = 1 To mCArray.ItemCount
      pData(CONST_NO) = mCArray(i, CONST_NO)
      pData(CONST_ORG_FULLCODE) = mCArray(i, CONST_ORG_FULLCODE)
      pData(CONST_DOH_NO) = mCArray(i, CONST_DOH_NO)
      pData(CONST_P6_01_DOC_NO) = mCArray(i, CONST_P6_01_DOC_NO)
      pData(CONST_P6_01_DOC_DATE) = mCArray(i, CONST_P6_01_DOC_DATE)
      pData(CONST_REPAIR_DATE) = mCArray(i, CONST_REPAIR_DATE)
      pData(CONST_CLOSE_DATE) = mCArray(i, CONST_CLOSE_DATE)
      pData(CONST_P4_05_DOC_NO) = mCArray(i, CONST_P4_05_DOC_NO)
      pData(CONST_P4_05_DOC_DATE) = mCArray(i, CONST_P4_05_DOC_DATE)
      pData(CONST_P4_05_DOC_STATUS) = mCArray(i, CONST_P4_05_DOC_STATUS)
      pData(CONST_EA2_DOC_NO) = mCArray(i, CONST_EA2_DOC_NO)
      pData(CONST_EA2_DOC_DATE) = mCArray(i, CONST_EA2_DOC_DATE)
      pData(CONST_PRICE) = mCArray(i, CONST_PRICE)
      pData(CONST_EA2_DOC_STATUS) = mCArray(i, CONST_EA2_DOC_STATUS)
      pData(CONST_P1_04_DOC_NO) = mCArray(i, CONST_P1_04_DOC_NO)
      pData(CONST_P1_04_DOC_DATE) = mCArray(i, CONST_P1_04_DOC_DATE)
      pData(CONST_PART_PRICE) = mCArray(i, CONST_PART_PRICE)
      pData(CONST_P1_04_DOC_STATUS) = mCArray(i, CONST_P1_04_DOC_STATUS)
      pData(CONST_ORG_FULLCODE_REPAIR) = mCArray(i, CONST_ORG_FULLCODE_REPAIR)
   
      mCArrayForExport.Add pData
   Next i

   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.MarginLeft = 600
   ctlPrintFile.MarginRight = 600
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArrayForExport 'mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = CONST_COL_COUNT_FOR_EXPORT 'CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^20|^42|^30|^30|^38|^41|^38|^40|^38|^30|^35|^30|^30|^30|^40|^38|^35|^30|^38;"
   ctlPrintFile.DataFormat = "^20|<42|<30|<30|^38|^41|^38|<40|^38|^30|<35|^30|>30|^30|<40|^38|>35|^30|<38;"
   ctlPrintFile.fontSize = 10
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

   frmMain.cStatusBar1.FormNo = mScreenNo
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
   Call mLock.init(Me)
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me)
   Call initGrid
   Call SETUI
   ctlPrintFile.Enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo
   
   mskMachineID.Mask = GetDohMask
   mOrgId(0) = gUser.ORG_ID
   mOrgCode(0) = gUser.Org_Code
   mOrgSubCode(0) = gUser.Org_SubCode
   mOrgName(0) = gUser.ORG_NAME
   mskOrgCode(0).Text = mOrgCode(0) & "-" & mOrgSubCode(0)
   txtOrgName(0).Text = mOrgName(0)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS381 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SrhServiceTableStatus() As Boolean
On Error GoTo ErrHandle
   Dim bFLAGPARTIAL As Boolean
   Dim bFLAGSAMEORG As Boolean
   Dim i As Long
   Dim j As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strLike As String
   
   Dim strDate0 As String
   Dim strDate1 As String
   Dim strOrgCode0 As String
   Dim strOrgCode1 As String
   Dim strTypeCode0 As String
   Dim strTypeCode1 As String
   Dim lngSumRec As Double
   SrhServiceTableStatus = False
   strServiceName = "E4_SrhEquipRepair"
   mCArray.Clear
   mCGridEx.Rebind
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If mskDate(0).Text <> gConstMskDate Then
      strDate0 = DateDMY2YMD(mskDate(0).Text)
   Else
      strDate0 = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "P6_01_DOC_DATE_FORM", strDate0) Then
      GoTo BEFORE_EXIT
   End If
   If mskDate(1).Text <> gConstMskDate Then
      strDate1 = DateDMY2YMD(mskDate(1).Text)
   Else
      If strDate0 <> gConstMskDate Then
         strDate1 = strDate0
      Else
         strDate1 = ""
      End If
   End If
   If Not SASDAddVar(gSASc, lngSin, "P6_01_DOC_DATE_TO", strDate1) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgCode1 = Format_OrgAddress(mskOrgCode(1).Text, False)
   If mskOrgCode(0).Text <> gConstOrgAddressFormat Then
      strOrgCode0 = Format_OrgAddress(mskOrgCode(0).Text, False)
      If mskOrgCode(1).Text = gConstOrgAddressFormat Then
         strOrgCode1 = strOrgCode0
      End If
   Else
      strOrgCode0 = ""
      strOrgCode1 = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_FROM", strOrgCode0) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_TO", strOrgCode1) Then
      GoTo BEFORE_EXIT
   End If
   
   strTypeCode0 = Trim$(txtEQ_TypeCode(0).Text)
   strTypeCode1 = Trim$(txtEQ_TypeCode(1).Text)
   If Len(strTypeCode0) > 0 And Len(strTypeCode1) = 0 Then
      strTypeCode1 = strTypeCode0
   End If

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      If mskMachineID.Text <> gConstMachineFormat9 Then
         If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace(mskMachineID.Text, "-", "")) Then
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If mskMachineID.Text <> gConstMachineFormat8 Then
         If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace(mskMachineID.Text, "-", "")) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If txtP6.Text <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "P6_01_DOC_NO", txtP6.Text) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboStatus.Text = CONST_C Then
      If Not SASDAddVar(gSASc, lngSin, "P6_01_STATUS", "C") Then
         GoTo BEFORE_EXIT
      End If
   ElseIf cboStatus.Text = CONST_O Then
       If Not SASDAddVar(gSASc, lngSin, "P6_01_STATUS", "O") Then
         GoTo BEFORE_EXIT
      End If
   Else
   
   End If
   If strTypeCode0 <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", strTypeCode0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If strTypeCode1 <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", strTypeCode1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   If lngRetCode <> RET_OK Then GoTo BEFORE_EXIT

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROWS"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean

'   For i = 0 To CONST_COL_COUNT - 1
'      aStart(i) = 1
'   Next i
'      aString(CONST_ORG_NAME) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME", i)
'      aString(CONST_DOH_NO) = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", i)
'      aString(CONST_P6_01_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P6_01_DOC_NO", i)
'      aString(CONST_P6_01_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "P6_01_DOC_DATE", i)
'      aString(CONST_REPAIR_DATE) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_DATE", i)
'      aString(CONST_CLOSE_DATE) = SASDGetValue_Array(gSASc, lngSout, "CLOSE_DATE", i)
'      aString(CONST_P4_05_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P4_05_DOC_NO", i)
'      aString(CONST_P4_05_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "P4_05_DOC_DATE", i)
'      aString(CONST_P4_05_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "P4_05_DOC_STATUS", i)
'      aString(CONST_EA2_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_NO", i)
'      aString(CONST_EA2_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_DATE", i)
'      aString(CONST_PRICE) = SASDGetValue_Array(gSASc, lngSout, "PRICE", i)
'      aString(CONST_EA2_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_STATUS", i)
'      aString(CONST_P1_04_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P1_04_DOC_NO", i)
'      aString(CONST_P1_04_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "P1_04_DOC_DATE", i)
'      aString(CONST_PART_PRICE) = SASDGetValue_Array(gSASc, lngSout, "PART_PRICE", i)
'      aString(CONST_P1_04_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "P1_04_DOC_STATUS", i)
'      aString(CONST_ORG_FULLCODE_REPAIR) = SASDGetValue_Array(gSASc, lngSout, "ORG_FULLCODE_REPAIR", i)
'      aString(CONST_REPAIR_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_REQ_ID", i)
'      aString(CONST_ORG_FULLCODE) = SASDGetValue_Array(gSASc, lngSout, "ORG_FULLCODE", i)
'      aString(CONST_REPAIR_ORDER_ID) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_ORDER_ID", i)
'      aString(CONST_SERVICE_PRIVATE_ID) = SASDGetValue_Array(gSASc, lngSout, "SERVICE_PRIVATE_ID", i)
'      aString(CONST_EA2_PART_REQ_STATUS) = SASDGetValue_Array(gSASc, lngSout, "EA2_PART_REQ_STATUS", i)
'      aString(CONST_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_ID", i)
'      aString(CONST_P1_04_PART_REQ_DESC) = SASDGetValue_Array(gSASc, lngSout, "P1_04_PART_REQ_DESC", i)
'      aString(CONST_P1_04_FLAG_PARTIAL_REC) = SASDGetValue_Array(gSASc, lngSout, "P1_04_FLAG_PARTIAL_REC", i)
'      aString(CONST_P1_04_FLAG_SAME_ORG) = SASDGetValue_Array(gSASc, lngSout, "P1_04_FLAG_SAME_ORG", i)

   For i = 0 To lngRecordCount - 1
      ReDim pData(CONST_COL_COUNT - 1) As String
      pData(CONST_NO) = i + 1
      pData(CONST_ORG_NAME) = SASDGetValue_Array(gSASc, lngSout, "ORG_NAME", i)
      pData(CONST_DOH_NO) = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", i)
      pData(CONST_P6_01_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P6_01_DOC_NO", i)
      pData(CONST_P6_01_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "P6_01_DOC_DATE", i)
      pData(CONST_REPAIR_DATE) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_DATE", i)
      pData(CONST_CLOSE_DATE) = SASDGetValue_Array(gSASc, lngSout, "CLOSE_DATE", i)
      pData(CONST_P4_05_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P4_05_DOC_NO", i)
      pData(CONST_P4_05_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "P4_05_DOC_DATE", i)
      pData(CONST_P4_05_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "P4_05_DOC_STATUS", i)
      pData(CONST_EA2_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_NO", i)
      pData(CONST_EA2_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_DATE", i)
      pData(CONST_PRICE) = SASDGetValue_Array(gSASc, lngSout, "PRICE", i)
      pData(CONST_EA2_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "EA2_DOC_STATUS", i)
      pData(CONST_P1_04_DOC_NO) = SASDGetValue_Array(gSASc, lngSout, "P1_04_DOC_NO", i)
      pData(CONST_P1_04_DOC_DATE) = SASDGetValue_Array(gSASc, lngSout, "P1_04_DOC_DATE", i)
      pData(CONST_PART_PRICE) = SASDGetValue_Array(gSASc, lngSout, "PART_PRICE", i)
      pData(CONST_P1_04_DOC_STATUS) = SASDGetValue_Array(gSASc, lngSout, "P1_04_DOC_STATUS", i)
      pData(CONST_ORG_FULLCODE_REPAIR) = SASDGetValue_Array(gSASc, lngSout, "ORG_FULLCODE_REPAIR", i)
      pData(CONST_REPAIR_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_REQ_ID", i)
      pData(CONST_ORG_FULLCODE) = SASDGetValue_Array(gSASc, lngSout, "ORG_FULLCODE", i)
      pData(CONST_REPAIR_ORDER_ID) = SASDGetValue_Array(gSASc, lngSout, "REPAIR_ORDER_ID", i)
      pData(CONST_SERVICE_PRIVATE_ID) = SASDGetValue_Array(gSASc, lngSout, "EA2_PART_REQ_STATUS", i)
      pData(CONST_EA2_PART_REQ_STATUS) = SASDGetValue_Array(gSASc, lngSout, "EA2_PART_REQ_STATUS", i)
      pData(CONST_PART_REQ_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_REQ_ID", i)
      pData(CONST_P1_04_PART_REQ_DESC) = SASDGetValue_Array(gSASc, lngSout, "P1_04_PART_REQ_DESC", i)
      pData(CONST_P1_04_FLAG_PARTIAL_REC) = SASDGetValue_Array(gSASc, lngSout, "P1_04_FLAG_PARTIAL_REC", i)
      pData(CONST_P1_04_FLAG_SAME_ORG) = SASDGetValue_Array(gSASc, lngSout, "P1_04_FLAG_SAME_ORG", i)
      
      If pData(CONST_ORG_FULLCODE) <> "" Then
         pData(CONST_ORG_FULLCODE) = Format_OrgAddress(pData(CONST_ORG_FULLCODE))
      End If
      
      If pData(CONST_ORG_FULLCODE_REPAIR) <> "" Then
         pData(CONST_ORG_FULLCODE_REPAIR) = Format_OrgAddress(pData(CONST_ORG_FULLCODE_REPAIR))
      End If
      
      If pData(CONST_DOH_NO) <> "" Then
         pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO))
      End If
      
      If pData(CONST_P6_01_DOC_DATE) <> "" Then
         pData(CONST_P6_01_DOC_DATE) = ThaiDate(pData(CONST_P6_01_DOC_DATE))
      End If
      If pData(CONST_REPAIR_DATE) <> "" Then
         pData(CONST_REPAIR_DATE) = ThaiDate(pData(CONST_REPAIR_DATE))
      End If
      If pData(CONST_CLOSE_DATE) <> "" Then
         pData(CONST_CLOSE_DATE) = ThaiDate(pData(CONST_CLOSE_DATE))
      End If
      If pData(CONST_P4_05_DOC_DATE) <> "" Then
         pData(CONST_P4_05_DOC_DATE) = ThaiDate(pData(CONST_P4_05_DOC_DATE))
      End If
      If pData(CONST_EA2_DOC_DATE) <> "" Then
         pData(CONST_EA2_DOC_DATE) = ThaiDate(pData(CONST_EA2_DOC_DATE))
      End If
      If pData(CONST_PRICE) <> "" Then
         pData(CONST_PRICE) = Format_Number(pData(CONST_PRICE), 2, True)
      End If
      If pData(CONST_P1_04_DOC_DATE) <> "" Then
         pData(CONST_P1_04_DOC_DATE) = ThaiDate(pData(CONST_P1_04_DOC_DATE))
      End If
      If pData(CONST_PART_PRICE) <> "" Then
         pData(CONST_PART_PRICE) = Format_Number(pData(CONST_PART_PRICE), 2, True)
      End If
      pData(CONST_EA2_DOC_STATUS) = GetDocStatus("E", pData(CONST_EA2_DOC_STATUS), pData(CONST_EA2_PART_REQ_STATUS))
      
      If Trim(pData(CONST_P1_04_FLAG_PARTIAL_REC)) = "Y" Then
         bFLAGPARTIAL = True
      Else
         bFLAGPARTIAL = False
      End If
      
      If Trim(pData(CONST_P1_04_FLAG_SAME_ORG)) = "Y" Then
         bFLAGSAMEORG = True
      Else
         bFLAGSAMEORG = False
      End If
      
      pData(CONST_P1_04_DOC_STATUS) = GetDocStatus("B", pData(CONST_P1_04_DOC_STATUS), pData(CONST_P1_04_PART_REQ_DESC), bFLAGPARTIAL, bFLAGSAMEORG)
      
      If "O" = Trim(pData(CONST_P4_05_DOC_STATUS)) Then
         pData(CONST_P4_05_DOC_STATUS) = CONST_O
      ElseIf "C" = Trim(pData(CONST_P4_05_DOC_STATUS)) Then
         pData(CONST_P4_05_DOC_STATUS) = CONST_C
      Else
         pData(CONST_P4_05_DOC_STATUS) = ""
      End If
      mCArray.Add pData
   Next i
   
   mDateFrom = mskDate(0).Text
   mDateTo = mskDate(1).Text
   mOrgFrom = mskOrgCode(0).Text & " " & txtOrgName(0).Text
   mOrgTo = mskOrgCode(1).Text & " " & txtOrgName(1).Text
   mTypeFrom = Trim$(txtEQ_TypeCode(0).Text)
   mTypeTo = Trim$(txtEQ_TypeCode(1).Text)

   mCGridEx.Rebind
   
   SrhServiceTableStatus = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchRepairExp")
   err.Raise gErrhandler.LastErrNo, "SearchRepairExp", gErrhandler.LastErrMsg
End Function



Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim IsFromSetFocus As Boolean
   ValidateData = False
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "จากวันที่", "ถึงวันที่") Then
         Me.Enabled = True
         If mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), True, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEQ_TypeCode(0), txtEQ_TypeCode(1), txtEQ_TypeName(0), txtEQ_TypeName(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEQ_TypeCode(0).Enabled Then txtEQ_TypeCode(0).SetFocus
      Else
         If txtEQ_TypeCode(1).Enabled Then txtEQ_TypeCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskMachineID_Change()
   On Error GoTo ErrHandle
   
'   txtOrgName(index).Text = ""
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(index As Integer)
   On Error GoTo ErrHandle
   txtOrgName(index).Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(index As Integer)
   On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode(index) Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrg(index) Then
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If mskOrgCode(index).Enabled Then
      Call SetHighLightMaskEdBox(mskOrgCode(index))
   End If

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

Private Function GetOrg(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   strTemp = ReplaceMask(mskOrgCode(index).Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode(index).Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   txtOrgName(index).Text = strData
   GetOrg = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function

Private Function GetEquipType(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngCode As Long
   Dim strMsg As String
   Dim strServiceName As String

   GetEquipType = False
   
   strServiceName = "E1_GetEquipType"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", Trim$(txtEQ_TypeCode(index).Text)) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDGet_Return(gSASc, lngSout, lngCode, strMsg)
   'If lngCode <> 0 Then
   '   If lngCode = RET_DATA_NOT_FOUND Then
   '      gDetail = strMsg
   '      MsgBox GetMsg(No_Data_Found, "รหัสประเภทเครื่องจักรกล"), vbExclamation
   '   Else
   '      gDetail = strMsg
   '      MsgBox GetMsg(Load_Data_Fail), vbExclamation
   '   End If
   '   GoTo BEFORE_EXIT
   'End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   txtEQ_TypeName(index).Text = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   
   GetEquipType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Function ValidateOrgCode(index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String
   Dim strCaption As String
   
   ValidateOrgCode = False
      
   If index = 0 Then
      strCaption = "จากหน่วยงาน"
   Else
      strCaption = "ถึงหน่วยงาน"
   End If
   
   If index <> 0 And mskOrgCode(index).Text = gConstOrgAddressFormat Then
      ValidateOrgCode = True
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(index).Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode(index).Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(index).Enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Sub txtEQ_TypeCode_Change(index As Integer)
On Error GoTo ErrHandle

   txtEQ_TypeName(index).Text = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEQ_TypeCode(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEQ_TypeCode(index).Text)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_TypeCode(txtEQ_TypeCode(index), txtEQ_TypeName(index), "รหัสประเภทเครื่องจักรกล", True) Then
      Me.Enabled = True
      If txtEQ_TypeCode(index).Enabled Then
         txtEQ_TypeCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEquipType(index) Then
      Me.Enabled = True
      If txtEQ_TypeCode(index).Enabled Then
         txtEQ_TypeCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If txtEQ_TypeCode(index).Enabled Then
      Call SetHighLightTextBox(txtEQ_TypeCode(index))
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEQ_TypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


