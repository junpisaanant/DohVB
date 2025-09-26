VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS805 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "สอบถามข้อมูลเครื่องจักรฯที่ขอจำหน่าย"
   ClientHeight    =   7350
   ClientLeft      =   1515
   ClientTop       =   2145
   ClientWidth     =   12030
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7350
   ScaleWidth      =   12030
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6645
      Left            =   45
      TabIndex        =   21
      Top             =   -75
      Width           =   11670
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1845
         Left            =   45
         TabIndex        =   22
         Top             =   150
         Width           =   11535
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   320
            Index           =   4
            Left            =   6900
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1395
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   3
            Left            =   3285
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   615
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   5355
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   225
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10250
            TabIndex        =   17
            Top             =   225
            Width           =   1180
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10250
            TabIndex        =   18
            Top             =   640
            Width           =   1180
         End
         Begin VB.Frame Frame4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท"
            ForeColor       =   &H00FF0000&
            Height          =   1140
            Left            =   5920
            TabIndex        =   27
            Top             =   135
            Width           =   4260
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เลือกทั้งหมด"
               Height          =   240
               Index           =   2
               Left            =   45
               TabIndex        =   16
               Top             =   855
               Width           =   4020
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เครื่องจักรกลอายุเกินอายุใช้งานมาตรฐานเกิน X เท่า"
               Height          =   240
               Index           =   1
               Left            =   45
               TabIndex        =   15
               Top             =   540
               Width           =   4155
            End
            Begin VB.OptionButton OptType 
               BackColor       =   &H00FFFFFF&
               Caption         =   "เครื่องจักรกลอายุเกินอายุใช้งานมาตรฐานไม่เกิน X เท่า"
               Height          =   240
               Index           =   0
               Left            =   45
               TabIndex        =   14
               Top             =   225
               Value           =   -1  'True
               Width           =   4155
            End
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   2
            Left            =   2565
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   1005
            Width           =   375
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   2565
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1395
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDescAdderssFrom 
            Height          =   315
            Left            =   2960
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   1395
            Width           =   2920
            _ExtentX        =   5159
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
            Left            =   1845
            TabIndex        =   5
            Top             =   1005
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
            Left            =   2960
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1005
            Width           =   2920
            _ExtentX        =   5159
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
            Left            =   1845
            TabIndex        =   0
            Top             =   225
            Width           =   720
            _ExtentX        =   1270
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
            Left            =   4020
            TabIndex        =   1
            Top             =   225
            Width           =   1305
            _ExtentX        =   2302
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
         Begin MSMask.MaskEdBox MskAddressFrom 
            Height          =   315
            Left            =   1845
            TabIndex        =   8
            Top             =   1395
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
            Height          =   315
            Left            =   1845
            TabIndex        =   3
            Top             =   615
            Width           =   1410
            _ExtentX        =   2487
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtDescAdderssTo 
            Height          =   315
            Left            =   7305
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1395
            Width           =   2925
            _ExtentX        =   5159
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
         Begin MSMask.MaskEdBox MskAddressTo 
            Height          =   315
            Left            =   6180
            TabIndex        =   11
            Top             =   1395
            Width           =   690
            _ExtentX        =   1217
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5955
            TabIndex        =   31
            Top             =   1455
            Width           =   180
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   240
            TabIndex        =   29
            Top             =   675
            Width           =   1560
         End
         Begin VB.Label lblDocNo1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บันทึกจน.1 "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2820
            TabIndex        =   26
            Top             =   285
            Width           =   1170
         End
         Begin VB.Label lblYear 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   450
            TabIndex        =   25
            Top             =   285
            Width           =   1350
         End
         Begin VB.Label lblEq 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   45
            TabIndex        =   24
            Top             =   1065
            Width           =   1755
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   540
            TabIndex        =   23
            Top             =   1455
            Width           =   1260
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4500
         Left            =   45
         TabIndex        =   19
         Top             =   2040
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7938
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
         FormatStyle(1)  =   "frmEMSS805.frx":0000
         FormatStyle(2)  =   "frmEMSS805.frx":015C
         FormatStyle(3)  =   "frmEMSS805.frx":020C
         FormatStyle(4)  =   "frmEMSS805.frx":02C0
         FormatStyle(5)  =   "frmEMSS805.frx":0398
         FormatStyle(6)  =   "frmEMSS805.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS805.frx":0530
      End
   End
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   540
      Left            =   45
      TabIndex        =   20
      Top             =   6555
      Width           =   11670
      Begin EMS.uEMSPrintSearch ctlPrintFile 
         Height          =   495
         Left            =   150
         TabIndex        =   28
         Top             =   30
         Width           =   9765
         _ExtentX        =   17224
         _ExtentY        =   873
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10140
         TabIndex        =   30
         Top             =   45
         Width           =   1335
      End
   End
End
Attribute VB_Name = "frmEMSS805"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS805"
Private Const SCREEN_ID = "EMSS805"
Private Const TITLE_NAME = "สืบค้นข้อมูลเครื่องจักรกลที่ขอจำหน่าย"



Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Const CONST_COL_COUNT = 24
Private Const CONST_NO = 0 'หมายเลขเครื่องจักรกล
Private Const CONST_DOH_NO = 1 'หมายเลขเครื่องจักรกล
'Private Const CONST_EQ_NAME = 2 'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
Private Const CONST_ORG_CODE_SCODE = 2 'รหัสหน่วยงานEx. 51000   -> VB. 510-00
Private Const CONST_EQ_MAKE_MODEL_NAME = 3 'ยี่ห้อ/รุ่น
'Private Const CONST_CHASSIS_NUM = 5 'หมายเลขคัชซีส์(ตัวรถ)
'Private Const CONST_ENGINE_NUM = 6 'หมายเลขเครื่องยนต์
'Private Const CONST_TOTAL_METER = 7 'มิเตอร์สะสม
Private Const CONST_PURCHASE_AMOUNT = 4 'ราคาซื้อได้มา
'Private Const CONST_EQUIP_VALUE = 5 'ราคาปัจจุบันตามสำนักงบฯ
Private Const CONST_VALUE_CURRENT = 5 'ราคาปัจจุบันตามดัชนีราคาผู้บริโภค
Private Const CONST_SUM_AMOUNT = 6 'ค่าซ่อมเป็น % ของดัชนีราคาผู้บริโภค
Private Const CONST_EQ_IND_ID = 7 'ดัชนีสภาตามจน.
Private Const CONST_DEFINE_WORK_YEAR = 8 'อายุมาตรฐาน(ปี)
Private Const CONST_REAL_LIFE = 9 'ใช้งานมาแล้ว(ปี)
Private Const CONST_FLAG_CAN_OPERATE_NAME = 10 'ใช้งานได้/ไม่ได้
Private Const CONST_ESTIMATE_VALUE = 11 'ประเมินมูลค่าตามสภาพเป็นจริง(บาท)
Private Const CONST_PER_VALUE = 12 'ประเมินมูลค่าเป็น % ของราคาปัจจุบันตามดัชนีราคาผู้บริโภค
Private Const CONST_EXCEED = 13 'จำนวนเท่า
Private Const CONST_PLAN_YEAR = 14 'แผนการจัดหาเครื่องจักรทดแทน(ปี)
Private Const CONST_LAST_REPAIR = 15 'ซ่อมใหญ่ครั้งสุดท้าย(ปี)
Private Const CONST_EQ_TYPE_NAME = 16 'ชื่อประเภทเครื่องจักรกล
Private Const CONST_EQ_CAP_NAME = 17 'ชื่อสมรรถนะ
Private Const CONST_FLAG_CAN_OPERATE = 18 ' Flag ใช้งานได้/ไม่ได้
Private Const CONST_EQ_NAME = 19 'ชื่อประเภทเครื่องจักรกล /ชื่อสมรรถนะ
Private Const CONST_CHASSIS_NUM = 20 'หมายเลขคัชซีส์(ตัวรถ)
Private Const CONST_ENGINE_NUM = 21 'หมายเลขเครื่องยนต์
Private Const CONST_TOTAL_METER = 22 'มิเตอร์สะสม
Private Const CONST_EQUIP_VALUE = 23 'ราคาปัจจุบันตามสำนักงบฯ

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   Call ClearMachine
   Call ClearTextBox
   Call bSetUI(Initial)
   ctlPrintFile.ClearField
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

   MskAddressTo.Text = gConstOrgAddressFormat
MskAddressFrom.Text = gConstOrgAddressFormat
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearTextBox")
   Err.Raise gErrhandler.LastErrNo, "ClearTextBox", gErrhandler.LastErrMsg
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

Private Sub cmdExit_KeyDown(KeyCode As Integer, Shift As Integer)
   Select Case KeyCode
      Case vbKeyTab
         Call txtYear.SetFocus
      Case Else
   End Select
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
   ElseIf Index = 1 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddressFrom, txtDescAdderssFrom)
   ElseIf Index = 2 Then
      Call ShowPopUpMachineType 'หารหัสประเภทเครื่องจักร
   ElseIf Index = 3 Then
      Call ShowPopUpMachine
   ElseIf Index = 4 Then
      'frmEMSS815.Show 1 'หาหน่วยงาน
      Call ShowPopUpOrg_Addresss(MskAddressTo, txtDescAdderssTo)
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

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtAdd As SmartTextBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815
frm.gAMPHUR_LEVEL = "Y"
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS805
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหา" & lblOrg.Caption
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gORG_CODE
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gORG_ID
   txtAdd.Text = frm.gOrg_Name
   Call ClearGrid
   mLock.UnlockUI
   If mskAd.enabled Then mskAd.SetFocus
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

Private Sub ShowPopUpDocNo()
On Error GoTo ErrHandle

Dim sDOC_NO As String
Dim errCode As Long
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
   If Not LoadData Then GoTo BEFORE_EXIT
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
   If Len(Trim$(txtDescAdderssFrom.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg.Caption & ":" & MskAddressFrom.Text & " " & txtDescAdderssFrom.Text
      separateChar = ","
   End If
   
   If Len(Trim$(txtDescAdderssTo.Text)) > 0 Then
      pCondition = pCondition & separateChar & "ถึง" & ":" & MskAddressTo.Text & " " & txtDescAdderssTo.Text
      separateChar = ","
   End If
   
   If Len(Trim$(txtDescMachType.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblEq.Caption & ":" & txtTypeCode.Text & " " & txtDescMachType.Text
      separateChar = ","
   End If
'################# Modifly 08/06/2004 ###############
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.PaperSize = pprA4
   ctlPrintFile.Orientation = orLandscape
   ctlPrintFile.HeaderFormat = "^2|^6|^4|^10|^6|^6|^6|^3|^4|^3|^4|^5|^6|^4;"
   ctlPrintFile.FontSize = 10
   ctlPrintFile.MarginLeft = 400
   ctlPrintFile.MarginRight = 400
   ctlPrintFile.GridData = grdEX
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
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
   
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call InitForm_Style(Me, True, True, False)
   Call InitialGrid
   Call bSetUI(Initial)
   Call ClearMachine
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   
   MskAddressFrom.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtDescAdderssFrom.Text = gUser.Org_Name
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

Private Sub InitialGrid()
On Error GoTo ErrHandle


Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdEX, False, True, True)

'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำ" & vbCrLf & "ดับ" & vbCrLf & "ที่", 1, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "เครื่องจักรกล", 3, jgexAlignCenter)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด" & vbCrLf & "เครื่องจักรกล", 5, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วย" & vbCrLf & "งาน", 2, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 4, jgexAlignLeft)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "คัชซีส์", 3, jgexAlignCenter)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "เครื่องยนต์", 3, jgexAlignCenter)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์" & vbCrLf & "สะสม", 2, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ" & vbCrLf & "หรือได้มา", 3, jgexAlignRight)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน" & vbCrLf & "ตามมาตรฐาน" & vbCrLf & "สำนักงบฯ", 4, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน" & vbCrLf & "ตามดัชนี" & vbCrLf & "ราคา" & vbCrLf & "ผู้บริโภค", 4, jgexAlignRight)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าซ่อม" & vbCrLf & "เป็น%" & vbCrLf & "ของดัชนี" & vbCrLf & "ราคา" & vbCrLf & "ผู้บริโภค", 5, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมิน" & vbCrLf & "ค่าซ่อม" & vbCrLf & "(บาท)", 5, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนี" & vbCrLf & "สภาพ" & vbCrLf & "ตาม" & vbCrLf & "จ.น.", 2, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุ" & vbCrLf & "มาตร" & vbCrLf & "ฐาน" & vbCrLf & "(ปี)", 2, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน" & vbCrLf & "มาแล้ว" & vbCrLf & "(ปี)", 2, jgexAlignCenter)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งานได้/" & vbCrLf & "ไม่ได้", 2, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สามารถ" & vbCrLf & "ปฏบัติงาน" & vbCrLf & "ได้/ไม่ได้", 3, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมิน" & vbCrLf & "มูลค่า" & vbCrLf & "ตามสภาพ" & vbCrLf & "เป็นจริง", 5, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมิน" & vbCrLf & "มูลค่าเป็น %" & vbCrLf & "ของราคา" & vbCrLf & "ปัจจุบัน" & vbCrLf & "ตามดัชนี" & vbCrLf & "ราคาผู้บริโภค", 5, jgexAlignRight)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน" & vbCrLf & "เท่า", 2, jgexAlignCenter)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แผนการ" & vbCrLf & "จัดหา" & vbCrLf & "เครื่องจักรกล" & vbCrLf & "แทน" & vbCrLf & "(ปี)", 4, jgexAlignCenter)
''Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซ่อมใหญ่" & vbCrLf & "ครั้งสุดท้าย" & vbCrLf & "(ปี)", 3, jgexAlignCenter)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_TYPE_NAME", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_CAP_NAME", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_CAN_OPERATE", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แผนการ" & vbCrLf & "จัดหา" & vbCrLf & "เครื่องจักรกล" & vbCrLf & "แทน" & vbCrLf & "(ปี)", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซ่อมใหญ่" & vbCrLf & "ครั้งสุดท้าย" & vbCrLf & "(ปี)", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด" & vbCrLf & "เครื่องจักรกล", 0, jgexAlignLeft, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "คัชซีส์", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลข" & vbCrLf & "เครื่องยนต์", 0, jgexAlignCenter, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์" & vbCrLf & "สะสม", 0, jgexAlignRight, , , False)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน" & vbCrLf & "ตามมาตรฐาน" & vbCrLf & "สำนักงบฯ", 0, jgexAlignRight, , , False)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อหรือได้มา", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน ตามดัชนีราคาผู้บริโภค", 4, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมินค่าซ่อม (บาท)", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ดัชนีสภาพตาม จน.", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุ มาตรฐาน (ปี)", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งานมาแล้ว (ปี)", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สามารถ ปฏบัติ งานได้/ไม่ได้", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมิน มูลค่าตามสภาพ เป็นจริง", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเมิน มูลค่าเป็น % ของราคาปัจจุบัน ตามดัชนีราคาผู้บริโภค", 5, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเท่า", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_TYPE_NAME", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "EQ_CAP_NAME", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "FLAG_CAN_OPERATE", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "แผนการจัดหา เครื่องจักรกลแทน (ปี)", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซ่อมปรับปรุงสภาพครั้งสุดท้าย (ปี)", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดเครื่องจักรกล", 0, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขคัชซีส์", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 0, jgexAlignCenter, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์สะสม", 0, jgexAlignRight, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาปัจจุบัน ตามมาตรฐาน สำนักงบฯ", 0, jgexAlignRight, , , False)

m_TotalWidth = 15

Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth)

Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
Call mCArray.init(CONST_COL_COUNT)
Call mCGridEx.InitObject(grdEX, mCArray, , False)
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
         ctlPrintFile.enabled = False
         cmdExit.Visible = True: cmdExit.enabled = True
         
      Case Enum_ScrMode.Ready
         ctlPrintFile.enabled = True
         cmdExit.Visible = True: cmdExit.enabled = True
   End Select
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Function
'Private Sub MskAddress_Change()
'On Error GoTo ErrHandle
'
'
'txtDescAdderss.Text = ""
'Call ClearGrid
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub MskAddress_GotFocus()
'On Error GoTo ErrHandle
'
'
'Call SetHighLightMaskEdBox(MskAddress)
'
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_GotFocus")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

'Private Sub MskAddress_KeyDown(KeyCode As Integer, Shift As Integer)
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'If KeyCode = vbKeyReturn Then
'   If MskAddress.Text <> gConstOrgAddressFormat Then
'      If Not GetOrg_ID(MskAddress, "หน่วยงาน") Then GoTo BEFORE_EXIT
'   End If
'End If
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "MskAddress_KeyDown")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, DescAdderss As SmartTextBox) As Boolean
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
DescAdderss.Text = pData(1)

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


Private Sub MskAddressFrom_Change()
On Error GoTo ErrHandle

txtDescAdderssFrom.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub MskAddressFrom_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddressFrom)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressTo_Change()
On Error GoTo ErrHandle

txtDescAdderssTo.Text = ""
Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressTo_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(MskAddressTo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressFrom_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddressFrom.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddressFrom, "ศูนย์เครื่องจักรกลจาก", txtDescAdderssFrom) Then GoTo BEFORE_EXIT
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

Private Sub MskAddressTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If KeyCode = vbKeyReturn Then
   If MskAddressTo.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(MskAddressTo, "ศูนย์เครื่องจักรกลจาก", txtDescAdderssTo) Then GoTo BEFORE_EXIT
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
   Err.Raise gErrhandler.LastErrNo, "OptType_Click", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo1_Change()
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo1_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtDocNo1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo1_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo1_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   ctlPrintFile.ClearField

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
Dim errCode As Long

If KeyCode = vbKeyReturn Then
      If Trim$(txtDocNo1.Text) <> "" Then
         sCode = Trim$(txtDocNo1.Text)
         If Not Check_JN1(errCode, "E", sCode) Then GoTo BEFORE_EXIT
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

Private Function Check_JN1(ByRef errCode As Long, ByVal sServiceType As String, sCode As String) As Boolean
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String
Dim sCode As String
Dim errCode As Long
ValidateData = False

    If Not Validate_Year(txtYear, True) Then
       mLock.UnlockUI
       If txtYear.enabled Then txtYear.SetFocus
       GoTo BEFORE_EXIT
    End If
    
    If Trim$(txtDocNo1.Text) <> "" Then
       sCode = Trim$(txtDocNo1.Text)
       If Not Check_JN1(errCode, "E", sCode) Then
          mLock.UnlockUI
          If txtDocNo1.enabled Then txtDocNo1.SetFocus
          GoTo BEFORE_EXIT
       End If
    End If
 
     If Not Validate_MskMachine(MskMachine, False, "หมายเลขเครื่องจักรกล") Then
       mLock.UnlockUI
       If MskMachine.enabled Then MskMachine.SetFocus
       GoTo BEFORE_EXIT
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
 
   If MskAddressFrom.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddressFrom.Text, sOrgCode, sOrgSubCode)
      MskAddressFrom.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddressFrom, True, "ศูนย์เครื่องจักรกล จาก") Then
         mLock.UnlockUI
         If MskAddressFrom.enabled Then MskAddressFrom.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddressFrom, "ศูนย์เครื่องจักรกล จาก", txtDescAdderssFrom) Then
            mLock.UnlockUI
            If MskAddressFrom.enabled Then MskAddressFrom.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

    If MskAddressTo.Text = gConstOrgAddressFormat Then
       MskAddressTo.Text = MskAddressFrom.Text
    End If

  If MskAddressTo.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskAddressTo.Text, sOrgCode, sOrgSubCode)
      MskAddressTo.Text = sOrgCode & "-" & sOrgSubCode
      If Not Validate_MskOrgAddress(MskAddressTo, True, "ศูนย์เครื่องจักรกล ถึง") Then
         mLock.UnlockUI
         If MskAddressTo.enabled Then MskAddressTo.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not GetOrg_ID(MskAddressTo, "ศูนย์เครื่องจักรกล จาก", txtDescAdderssTo) Then
            mLock.UnlockUI
            If MskAddressTo.enabled Then MskAddressTo.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
  End If
  
   If Not CheckOrgFromTo(MskAddressFrom.Text, MskAddressTo.Text, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง") Then
      Me.enabled = True
      If MskAddressTo.enabled Then MskAddressTo.SetFocus
      GoTo BEFORE_EXIT
   End If

    If Not OptType(0).value And Not OptType(1).value And Not OptType(2).value Then
       Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ประเภท"), , vbExclamation, MSG_TITLE_EXCLAMATION)
       mLock.UnlockUI
       If OptType(0).Visible And OptType(0).enabled Then OptType(0).SetFocus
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
Dim lngRowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim in_SERVICE_OPTION As String
Dim in_DOC_NO As String
Dim in_BUDGET_YEAR As String
Dim in_ORG_CODE_SCODE_FROM As String
Dim in_ORG_CODE_SCODE_TO As String
Dim in_EQ_TYPE_CODE_FROM As String
Dim in_EQ_TYPE_CODE_TO As String
Dim in_FLAG_EXCEED As String
Dim in_DOH_NO As String
Dim out_ORG_CODE_SCODE As String
Dim out_DOH_NO As String
Dim out_EQ_TYPE_NAME As String
Dim out_EQ_CAP_NAME As String
Dim out_EQ_MAKE_MODEL_NAME As String
Dim out_CHASSIS_NUM As String
Dim out_ENGINE_NUM As String
Dim out_TOTAL_METER As String
Dim out_PURCHASE_AMOUNT As String
Dim out_EQUIP_VALUE As String
Dim out_VALUE_CURRENT As String
Dim out_SUM_AMOUNT As String
Dim out_EQ_IND_ID As String
Dim out_DEFINE_WORK_YEAR As String
Dim out_REAL_LIFE As String
Dim out_FLAG_CAN_OPERATE As String
Dim out_ESTIMATE_VALUE As String, out_PER_VALUE As String
Dim out_EXCEED As String
Dim out_PLAN_YEAR As String
Dim out_LAST_REPAIR As String
Dim lng_DOH_NO As Long, lng_EQ_NAME As Long, lng_ORG_CODE_SCODE As Long
Dim lng_EQ_MAKE_MODEL_NAME As Long, lng_CHASSIS_NUM As Long, lng_ENGINE_NUM As Long
Dim lng_TOTAL_METER As Long, lng_PURCHASE_AMOUNT As Long, lng_EQUIP_VALUE As Long
Dim lng_VALUE_CURRENT As Long, lng_SUM_AMOUNT As Long, lng_EQ_IND_ID As Long
Dim lng_DEFINE_WORK_YEAR As Long, lng_REAL_LIFE As Long, lng_FLAG_CAN_OPERATE_NAME As Long
Dim lng_ESTIMATE_VALUE As Long, lng_PER_VALUE As Long, lng_EXCEED As Long
Dim lng_PLAN_YEAR As Long, lng_LAST_REPAIR As Long, lng_EQ_TYPE_NAME As Long
Dim lng_EQ_CAP_NAME As Long, lng_FLAG_CAN_OPERATE As Long

Dim mServiceName As String
Dim blnEOF As Boolean
Dim sSplit As Variant

LoadData = False
mCArray.Clear

in_SERVICE_OPTION = "1"
in_BUDGET_YEAR = Trim$(txtYear.Text)
If MskAddressFrom.Text <> gConstOrgAddressFormat Then
   in_ORG_CODE_SCODE_FROM = Format_OrgAddress(Trim$(MskAddressFrom.Text), False)
   in_ORG_CODE_SCODE_TO = in_ORG_CODE_SCODE_FROM
'   in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(MskAddressTo.Text), False)
End If
If MskAddressTo.Text <> gConstOrgAddressFormat Then
   in_ORG_CODE_SCODE_TO = Format_OrgAddress(Trim$(MskAddressTo.Text), False)
End If
in_EQ_TYPE_CODE_FROM = Trim$(txtTypeCode.Text)
in_EQ_TYPE_CODE_TO = in_EQ_TYPE_CODE_FROM 'ทำให้เกิดว่า ถ้าหากไม่มี FROM ผลค้นหาจะเป็น ไม่มี ทั้ง From และ To

in_DOC_NO = Trim$(txtDocNo1.Text)
If OptType(0).value Then
   in_FLAG_EXCEED = Trim$(DISPOSAL_TYPE_NO_EXCEED)
ElseIf OptType(1).value Then
   in_FLAG_EXCEED = Trim$(DISPOSAL_TYPE_EXCEED)
Else
   in_FLAG_EXCEED = ""
End If
in_DOH_NO = Replace$(Format_Machine(MskMachine.Text, False), "_", "")

pSASD = gSaSc.SASDAlloc
If Not modUtil.SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", in_SERVICE_OPTION) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", in_BUDGET_YEAR) Then GoTo BEFORE_EXIT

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

mServiceName = "E8_RepEMSR801"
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
out_EQ_MAKE_MODEL_NAME = SASDGetValue(gSaSc, rcode, "EQ_MAKE_MODEL_NAME")
out_CHASSIS_NUM = SASDGetValue(gSaSc, rcode, "CHASSIS_NUM")
out_ENGINE_NUM = SASDGetValue(gSaSc, rcode, "ENGINE_NUM")
out_TOTAL_METER = SASDGetValue(gSaSc, rcode, "TOTAL_METER")
out_PURCHASE_AMOUNT = SASDGetValue(gSaSc, rcode, "PURCHASE_AMOUNT")
out_EQUIP_VALUE = SASDGetValue(gSaSc, rcode, "EQUIP_VALUE")
out_VALUE_CURRENT = SASDGetValue(gSaSc, rcode, "VALUE_CURRENT")
out_SUM_AMOUNT = SASDGetValue(gSaSc, rcode, "SUM_AMOUNT")
out_EQ_IND_ID = SASDGetValue(gSaSc, rcode, "EQ_IND_ID")
out_DEFINE_WORK_YEAR = SASDGetValue(gSaSc, rcode, "DEFINE_WORK_YEAR")
out_REAL_LIFE = SASDGetValue(gSaSc, rcode, "REAL_LIFE")
out_FLAG_CAN_OPERATE = SASDGetValue(gSaSc, rcode, "FLAG_CAN_OPERATE")
out_ESTIMATE_VALUE = SASDGetValue(gSaSc, rcode, "ESTIMATE_VALUE")
out_PER_VALUE = SASDGetValue(gSaSc, rcode, "PER_VALUE")
out_EXCEED = SASDGetValue(gSaSc, rcode, "EXCEED")
out_PLAN_YEAR = SASDGetValue(gSaSc, rcode, "PLAN_YEAR")
out_LAST_REPAIR = SASDGetValue(gSaSc, rcode, "LAST_REPAIR")

lngRowCount = SASDGetValue(gSaSc, rcode, ROW_COUNT)
ReDim pData(CONST_COL_COUNT - 1) As String

lng_DOH_NO = 1: lng_EQ_NAME = 1: lng_ORG_CODE_SCODE = 1
lng_EQ_MAKE_MODEL_NAME = 1: lng_CHASSIS_NUM = 1: lng_ENGINE_NUM = 1
lng_TOTAL_METER = 1: lng_PURCHASE_AMOUNT = 1: lng_EQUIP_VALUE = 1
lng_VALUE_CURRENT = 1: lng_SUM_AMOUNT = 1: lng_EQ_IND_ID = 1
lng_DEFINE_WORK_YEAR = 1: lng_REAL_LIFE = 1: lng_FLAG_CAN_OPERATE_NAME = 1
lng_ESTIMATE_VALUE = 1: lng_PER_VALUE = 1: lng_EXCEED = 1
lng_PLAN_YEAR = 1: lng_LAST_REPAIR = 1: lng_EQ_TYPE_NAME = 1
lng_EQ_CAP_NAME = 1: lng_FLAG_CAN_OPERATE = 1

For i = 1 To lngRowCount

   pData(CONST_NO) = i
   pData(CONST_DOH_NO) = Trim$(GetParam(out_DOH_NO, lng_DOH_NO, blnEOF))
   pData(CONST_DOH_NO) = IIf(pData(CONST_DOH_NO) <> "", Format_Machine(pData(CONST_DOH_NO), True), pData(CONST_DOH_NO))
   pData(CONST_EQ_TYPE_NAME) = GetParam(out_EQ_TYPE_NAME, lng_EQ_TYPE_NAME, blnEOF)
   pData(CONST_EQ_CAP_NAME) = GetParam(out_EQ_CAP_NAME, lng_EQ_CAP_NAME, blnEOF)
   pData(CONST_EQ_NAME) = pData(CONST_EQ_TYPE_NAME) & " " & pData(CONST_EQ_CAP_NAME)
   pData(CONST_ORG_CODE_SCODE) = Trim$(GetParam(out_ORG_CODE_SCODE, lng_ORG_CODE_SCODE, blnEOF))
   pData(CONST_ORG_CODE_SCODE) = IIf(pData(CONST_ORG_CODE_SCODE) <> "", Format_OrgAddress(pData(CONST_ORG_CODE_SCODE), True), pData(CONST_ORG_CODE_SCODE))
   pData(CONST_EQ_MAKE_MODEL_NAME) = GetParam(out_EQ_MAKE_MODEL_NAME, lng_EQ_MAKE_MODEL_NAME, blnEOF)
   pData(CONST_CHASSIS_NUM) = GetParam(out_CHASSIS_NUM, lng_CHASSIS_NUM, blnEOF)
   pData(CONST_ENGINE_NUM) = GetParam(out_ENGINE_NUM, lng_ENGINE_NUM, blnEOF)
   pData(CONST_TOTAL_METER) = GetParam(out_TOTAL_METER, lng_TOTAL_METER, blnEOF)
   pData(CONST_PURCHASE_AMOUNT) = Format_Number(GetParam(out_PURCHASE_AMOUNT, lng_PURCHASE_AMOUNT, blnEOF), 2, True)
   pData(CONST_EQUIP_VALUE) = Format_Number(GetParam(out_EQUIP_VALUE, lng_EQUIP_VALUE, blnEOF), 2, True)
   pData(CONST_VALUE_CURRENT) = Format_Number(GetParam(out_VALUE_CURRENT, lng_VALUE_CURRENT, blnEOF), 2, True)
   pData(CONST_SUM_AMOUNT) = Format_Number(GetParam(out_SUM_AMOUNT, lng_SUM_AMOUNT, blnEOF), 2, True)
   pData(CONST_EQ_IND_ID) = GetParam(out_EQ_IND_ID, lng_EQ_IND_ID, blnEOF)
   pData(CONST_DEFINE_WORK_YEAR) = GetParam(out_DEFINE_WORK_YEAR, lng_DEFINE_WORK_YEAR, blnEOF)
   pData(CONST_REAL_LIFE) = GetParam(out_REAL_LIFE, lng_REAL_LIFE, blnEOF)
   pData(CONST_FLAG_CAN_OPERATE) = GetParam(out_FLAG_CAN_OPERATE, lng_FLAG_CAN_OPERATE, blnEOF)
   If Trim$(pData(CONST_FLAG_CAN_OPERATE)) = FLAG_Y Then
      pData(CONST_FLAG_CAN_OPERATE_NAME) = "ใช้ได้"
   ElseIf Trim$(pData(CONST_FLAG_CAN_OPERATE)) = FLAG_N Then
      pData(CONST_FLAG_CAN_OPERATE_NAME) = "ใช้ไม่ได้"
   Else
      pData(CONST_FLAG_CAN_OPERATE_NAME) = ""
   End If
   pData(CONST_ESTIMATE_VALUE) = Format_Number(GetParam(out_ESTIMATE_VALUE, lng_ESTIMATE_VALUE, blnEOF), 2, True)
   pData(CONST_PER_VALUE) = Format_Number(GetParam(out_PER_VALUE, lng_PER_VALUE, blnEOF), 2, False)
   pData(CONST_EXCEED) = Format_Number(GetParam(out_EXCEED, lng_EXCEED, blnEOF), 1, False)
   pData(CONST_PLAN_YEAR) = GetParam(out_PLAN_YEAR, lng_PLAN_YEAR, blnEOF)
   pData(CONST_LAST_REPAIR) = GetParam(out_LAST_REPAIR, lng_LAST_REPAIR, blnEOF)
   
   mCArray.Add pData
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

