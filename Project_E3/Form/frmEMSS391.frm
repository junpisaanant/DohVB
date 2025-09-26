VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS391 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7035
   ClientLeft      =   1740
   ClientTop       =   2535
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7035
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   90
      TabIndex        =   22
      Top             =   6480
      Width           =   10155
      _ExtentX        =   17912
      _ExtentY        =   873
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   2205
      Left            =   60
      TabIndex        =   25
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10170
         TabIndex        =   21
         Top             =   600
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10170
         TabIndex        =   20
         Top             =   240
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "เงื่อนไขการสืบค้น"
         Height          =   1965
         Left            =   90
         TabIndex        =   26
         Top             =   180
         Width           =   11325
         Begin VB.ComboBox cboFlagForJob 
            Height          =   315
            ItemData        =   "frmEMSS391.frx":0000
            Left            =   6330
            List            =   "frmEMSS391.frx":0010
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   780
            Width           =   3135
         End
         Begin VB.CheckBox chkFlagSubOrg 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รวมแขวง"
            Height          =   300
            Left            =   6330
            TabIndex        =   3
            Top             =   60
            Width           =   975
         End
         Begin VB.CommandButton cmdEQ_Type 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   7080
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   1140
            Width           =   300
         End
         Begin VB.CommandButton cmdEQ_Type 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2220
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1140
            Width           =   300
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Left            =   2220
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   60
            Width           =   300
         End
         Begin VB.ComboBox cboModelType 
            Height          =   315
            ItemData        =   "frmEMSS391.frx":0055
            Left            =   1530
            List            =   "frmEMSS391.frx":0062
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   420
            Width           =   3555
         End
         Begin VB.ComboBox cboEQ_Status 
            Height          =   315
            Left            =   6330
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   1500
            Width           =   2205
         End
         Begin VB.CommandButton cmdMachineID 
            Caption         =   "..."
            Height          =   300
            Left            =   3000
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   1500
            Width           =   300
         End
         Begin VB.CheckBox chkFlagInvert 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกลที่ไม่มีการหล่อลื่น/ซ่อม"
            Height          =   300
            Left            =   6330
            TabIndex        =   5
            Top             =   420
            Width           =   2775
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2790
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   780
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   4800
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   780
            Width           =   300
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2550
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   60
            Width           =   2925
            _ExtentX        =   5159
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
            Left            =   1530
            TabIndex        =   11
            Top             =   1140
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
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
            Left            =   2550
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1140
            Width           =   2925
            _ExtentX        =   5159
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
         Begin EMS.SmartTextBox txtEQ_TypeName 
            Height          =   315
            Index           =   1
            Left            =   7410
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   1140
            Width           =   2925
            _ExtentX        =   5159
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
            Left            =   1530
            TabIndex        =   0
            Top             =   60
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
            Height          =   300
            Left            =   1680
            TabIndex        =   17
            Top             =   1500
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1530
            TabIndex        =   6
            Top             =   780
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   3510
            TabIndex        =   8
            Top             =   780
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEQ_TypeCode 
            Height          =   315
            Index           =   1
            Left            =   6330
            TabIndex        =   14
            Top             =   1140
            Width           =   705
            _ExtentX        =   1244
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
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
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชนิดเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   210
            TabIndex        =   35
            Top             =   450
            Width           =   1275
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5910
            TabIndex        =   34
            Top             =   1200
            Width           =   315
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประเภทเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   -720
            TabIndex        =   33
            Top             =   1170
            Width           =   2205
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   32
            Top             =   120
            Width           =   1260
         End
         Begin VB.Label lblEQ_Status 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   4830
            TabIndex        =   31
            Top             =   1530
            Width           =   1395
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   30
            Top             =   1560
            Width           =   1635
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หล่อลื่น/ซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   5250
            TabIndex        =   29
            Top             =   810
            Width           =   975
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดงาน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Index           =   0
            Left            =   570
            TabIndex        =   28
            Top             =   810
            Width           =   915
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   1
            Left            =   3150
            TabIndex        =   27
            Top             =   810
            Width           =   255
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10380
      TabIndex        =   23
      Top             =   6510
      Width           =   1155
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4215
      Left            =   30
      TabIndex        =   24
      Top             =   2220
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   7435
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
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS391.frx":00CA
      Column(2)       =   "frmEMSS391.frx":01F2
      Column(3)       =   "frmEMSS391.frx":032A
      Column(4)       =   "frmEMSS391.frx":045E
      Column(5)       =   "frmEMSS391.frx":059A
      Column(6)       =   "frmEMSS391.frx":06DA
      Column(7)       =   "frmEMSS391.frx":0816
      Column(8)       =   "frmEMSS391.frx":0932
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS391.frx":0A66
      FormatStyle(2)  =   "frmEMSS391.frx":0B46
      FormatStyle(3)  =   "frmEMSS391.frx":0CA2
      FormatStyle(4)  =   "frmEMSS391.frx":0D52
      FormatStyle(5)  =   "frmEMSS391.frx":0E06
      FormatStyle(6)  =   "frmEMSS391.frx":0EDE
      ImageCount      =   0
      PrinterProperties=   "frmEMSS391.frx":0F96
   End
End
Attribute VB_Name = "frmEMSS391"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 9
Private Const CONST_COL_COUNT_EQUIP_STATUS = 2
Private Const CONST_ORDER = 0
Private Const CONST_ORG_CODENAME_OWNER = 1
Private Const CONST_ORG_CODENAME_RENT = 2
Private Const CONST_DOH_NO = 3
Private Const CONST_EQ_TYPE_NAME = 4
Private Const CONST_EQ_MAKE_NAME = 5
Private Const CONST_EQ_MODEL_NAME = 6
Private Const CONST_LICENSE_NUM = 7
Private Const CONST_EQ_STATUS = 8
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private mOrgId As String
Private mSpID As String
Private mOrgCode As String
Private mOrgSubCode As String
Private mOrgName As String
Private mModelType As String
Private mEqTypeFrom As String
Private mEqTypeTo As String
Private mOrg As String
Private Const MODULE_NAME = "frmEMSS391"
Private maFlagForJob() As String
Private mScreenNo As String
Dim mRowCount As Long
Private Const TITLE_NAME = "สืบค้นรายงานสรุปเครื่องจักรกล"
Private mLock As clsLockUI
Private mCArray_EquipStatus As CGrdArray
Private Enum COL
   EQUIP_STATUS = 0
   EQUIP_STATUS_NAME
End Enum

Private Sub cboModelType_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboModelType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub chkFlagInvert_Click()
   If chkFlagInvert.value = 0 Then
      cboFlagForJob.Enabled = False
      mskDate(0).Enabled = False
      mskDate(1).Enabled = False
      cmdDate(0).Enabled = False
      cmdDate(1).Enabled = False
      Label5.ForeColor = &H0&
      lblDate(0).ForeColor = &H0&
   Else
      cboFlagForJob.Enabled = True
      mskDate(0).Enabled = True
      mskDate(1).Enabled = True
      cmdDate(0).Enabled = True
      cmdDate(1).Enabled = True
      Label5.ForeColor = &HFF0000
      lblDate(0).ForeColor = &HFF0000
   End If
End Sub

Private Sub chkFlagSubOrg_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkFlagSubOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function LoadDataEquipStatus() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT_EQUIP_STATUS) As String
   Dim i As Long
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_EQ_STATUS As String
   Dim out_EQ_STATUS_NAME As String
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_EQ_STATUS As Long
   Dim lng_EQ_STATUS_NAME As Long
   Dim blnEOF As Boolean
   LoadDataEquipStatus = False
   Call mCArray_EquipStatus.init(CONST_COL_COUNT_EQUIP_STATUS)
   mCArray_EquipStatus.Clear
   cboEQ_Status.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   If Not CallService(gSASc, "E1_LstEquipStatus", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   out_EQ_STATUS = SASDGetValue(gSASc, rcode, "EQ_STATUS")
   out_EQ_STATUS_NAME = SASDGetValue(gSASc, rcode, "EQ_STATUS_NAME")
   RowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   lng_EQ_STATUS = 1
   lng_EQ_STATUS_NAME = 1
   For i = 0 To RowCount - 1
      pData(COL.EQUIP_STATUS) = Trim$(GetParam(out_EQ_STATUS, lng_EQ_STATUS, blnEOF))
      pData(COL.EQUIP_STATUS_NAME) = Trim$(GetParam(out_EQ_STATUS_NAME, lng_EQ_STATUS_NAME, blnEOF))
      
      mCArray_EquipStatus.Add pData
      Call cboEQ_Status.AddItem(pData(COL.EQUIP_STATUS_NAME), i)
   Next i

   LoadDataEquipStatus = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRegion")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   cboModelType.listindex = 0
   mskOrgCode.Text = gConstOrgAddressFormat
   chkFlagSubOrg.value = 0
   txtEQ_TypeCode(0).Text = ""
   txtEQ_TypeCode(1).Text = ""

   Call ClearGrid
   ctlPrintFile.ClearField
   cboEQ_Status.listindex = -1
   Me.Enabled = True
   If cboModelType.Enabled Then
      cboModelType.SetFocus
   End If
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then
      mskMachineID.Text = gConstMachineFormat9
   Else
      mskMachineID.Text = gConstMachineFormat8
   End If
   
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   cboFlagForJob.listindex = 0
   chkFlagInvert.value = 0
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

Private Sub cmdOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectOrg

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

'   Dim errcode As Long
'   Dim mClsReport As clsReport
'
'   Set mClsReport = New clsRptEMSF391
'
''#############  Load Form Preview ################
'   Load frmPreview
'   Set mClsReport.CGridArray = mCArray
'   Set mClsReport.VSPrinter = frmPreview.mSVSP
'
'   Call mClsReport.AddParam(mModelType, "MODEL_TYPE")
'   Call mClsReport.AddParam(mOrg, "ORG")
'   Call mClsReport.AddParam(mEqTypeFrom, "TYPE_CODE_FORM")
'   Call mClsReport.AddParam(mEqTypeTo, "TYPE_CODE_TO")
'
''############# Preview Report ################
'   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
''############# Show Report ################
'
'   Call Openform_Child(frmPreview, , True)
   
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
   
   If mskOrgCode.Text <> gConstOrgAddressFormat And Len(txtOrgName.Text) = 0 Then
      If Not GetOrg Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Len(txtEQ_TypeCode(0).Text) > 0 And Len(txtEQ_TypeName(0).Text) = 0 Then
      If Not GetEquipType(0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Len(txtEQ_TypeCode(1).Text) > 0 And Len(txtEQ_TypeName(1).Text) = 0 Then
      If Not GetEquipType(1) Then
         GoTo BEFORE_EXIT
      End If
   End If

   ctlPrintFile.Enabled = True

   If Not SearchEquipByRentOrg Then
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

Private Function GetChkFlagInvert() As String
   If chkFlagInvert.value = 0 Then
      GetChkFlagInvert = CONST_N
   Else
      GetChkFlagInvert = CONST_Y
   End If
End Function

Private Function SearchEquipByRentOrg() As Boolean
On Error GoTo ErrHandle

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
   Dim strT As String
   Dim strD As String
   Dim sEQ_STATUS As String
   Dim sFlag_Invert As String
   Dim sMskDate As String
   Dim sFLAGFORJOB As String
   SearchEquipByRentOrg = False
   
   strServiceName = "E3_SrhEquipByRentOrg"
   
   mCArray.Clear
   mCGridEx.Rebind
   'grdData.ColumnAutoResize = True
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", mOrgId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", cboModelType.listindex + 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "FLAG_SUB_ORG", IIf(chkFlagSubOrg.value = 1, "Y", "N")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", txtEQ_TypeCode(0).Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", txtEQ_TypeCode(1).Text) Then
      GoTo BEFORE_EXIT
   End If
   
   sEQ_STATUS = mCArray_EquipStatus(cboEQ_Status.listindex + 1, COL.EQUIP_STATUS)
   If Not SASDAddVar(gSASc, lngSin, "EQ_STATUS", sEQ_STATUS) Then
      GoTo BEFORE_EXIT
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
   
   sFlag_Invert = GetChkFlagInvert
   If Not SASDAddVar(gSASc, lngSin, "FLAG_INVERT", sFlag_Invert) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkFlagInvert.value <> 0 Then
      sFLAGFORJOB = maFlagForJob(cboFlagForJob.listindex)
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", sFLAGFORJOB) Then
         GoTo BEFORE_EXIT
      End If
   
      sMskDate = DateDMY2YMD(mskDate(0))
      If Not SASDAddVar(gSASc, lngSin, "DATE_FROM", sMskDate) Then
         GoTo BEFORE_EXIT
      End If
      
      sMskDate = DateDMY2YMD(mskDate(1))
         If Not SASDAddVar(gSASc, lngSin, "DATE_TO", sMskDate) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_ORDER) = CStr(i + 1)
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(CONST_EQ_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_NAME")
   aString(CONST_EQ_MODEL_NAME) = SASDGetValue(gSASc, lngSout, "EQ_MODEL_NAME")
   aString(CONST_EQ_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   aString(CONST_LICENSE_NUM) = SASDGetValue(gSASc, lngSout, "LICENSE_NUM")
   aString(CONST_ORG_CODENAME_OWNER) = SASDGetValue(gSASc, lngSout, "ORG_CODENAME_OWNER")
   aString(CONST_ORG_CODENAME_RENT) = SASDGetValue(gSASc, lngSout, "ORG_CODENAME_RENT")
   aString(CONST_EQ_STATUS) = SASDGetValue(gSASc, lngSout, "EQ_STATUS_NAME")
   For i = 0 To lngRecordCount - 1
   
      pData(CONST_ORDER) = CStr(i + 1)
      pData(CONST_DOH_NO) = Format_Machine(GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO)), True)
      pData(CONST_EQ_MAKE_NAME) = GetParam(aString(CONST_EQ_MAKE_NAME), aStart(CONST_EQ_MAKE_NAME), aEof(CONST_EQ_MAKE_NAME))
      pData(CONST_EQ_MODEL_NAME) = GetParam(aString(CONST_EQ_MODEL_NAME), aStart(CONST_EQ_MODEL_NAME), aEof(CONST_EQ_MODEL_NAME))
      pData(CONST_EQ_TYPE_NAME) = GetParam(aString(CONST_EQ_TYPE_NAME), aStart(CONST_EQ_TYPE_NAME), aEof(CONST_EQ_TYPE_NAME))
      pData(CONST_LICENSE_NUM) = GetParam(aString(CONST_LICENSE_NUM), aStart(CONST_LICENSE_NUM), aEof(CONST_LICENSE_NUM))
      pData(CONST_ORG_CODENAME_OWNER) = GetParam(aString(CONST_ORG_CODENAME_OWNER), aStart(CONST_ORG_CODENAME_OWNER), aEof(CONST_ORG_CODENAME_OWNER))
      pData(CONST_ORG_CODENAME_RENT) = GetParam(aString(CONST_ORG_CODENAME_RENT), aStart(CONST_ORG_CODENAME_RENT), aEof(CONST_ORG_CODENAME_RENT))
      pData(CONST_EQ_STATUS) = GetParam(aString(CONST_EQ_STATUS), aStart(CONST_EQ_STATUS), aEof(CONST_EQ_STATUS))
            
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mModelType = cboModelType.List(cboModelType.listindex)
   mOrg = mskOrgCode.Text & " " & txtOrgName.Text
   mEqTypeFrom = Trim$(txtEQ_TypeCode(0).Text)
   mEqTypeTo = Trim$(txtEQ_TypeCode(1).Text)
   
   mCGridEx.Rebind
   
   SearchEquipByRentOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchEquipByRentOrg")
   err.Raise gErrhandler.LastErrNo, "SearchEquipByRentOrg", gErrhandler.LastErrMsg
End Function
   
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim IsFromSetFocus As Boolean
   ValidateData = False

   If Not ValidateOrgCode Then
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

   
   If cboModelType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "ชนิดเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboModelType.Enabled Then cboModelType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkFlagInvert.value = 1 Then
      If Not Validate_Date(mskDate(0).Text, True, , "วันที่ปิดงาน จาก", , False) Then
         mLock.UnlockUI
         If mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date(mskDate(1).Text, False, , "วันที่ปิดงาน ถึง", , False) Then
         mLock.UnlockUI
         If mskDate(1).Enabled Then
            mskDate(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ปิดงาน จาก", "วันที่ปิดงาน ถึง") Then
         mLock.UnlockUI
         If mskDate(0).Enabled Then
            mskDate(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "validateData")
   err.Raise gErrhandler.LastErrNo, "validateData", gErrhandler.LastErrMsg
End Function

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim separateChar As String
   Dim pCondition As String

   If mCArray.ItemCount = 0 Then
      mModelType = cboModelType.List(cboModelType.listindex)
      mOrg = mskOrgCode.Text & " " & txtOrgName.Text
      mEqTypeFrom = Trim$(txtEQ_TypeCode(0).Text)
      mEqTypeTo = Trim$(txtEQ_TypeCode(1).Text)
   End If

   separateChar = ""
   
   If Len(mModelType) > 0 Then
      pCondition = pCondition & separateChar & "ชนิดเครื่องจักรกล " & mModelType
      separateChar = ", "
   End If
   
   If Trim$(mOrg) <> gConstOrgAddressFormat Then
      pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล " & mOrg
      separateChar = ", "
   End If
   
   If Len(mEqTypeFrom) > 0 Then
      pCondition = pCondition & separateChar & "รหัสประเภทเครื่องจักรกล " & mEqTypeFrom
      If Len(mEqTypeTo) > 0 Then
         pCondition = pCondition & " ถึง " & mEqTypeTo
      End If
      separateChar = ", "
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = False
   ctlPrintFile.FontSize = 12
   ctlPrintFile.MarginLeft = 700
   ctlPrintFile.MarginRight = 700
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^6|^18|^18|^12|^12|^10|^10|^12|^12;"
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Set mCArray = New CGrdArray
   Set mCGridEx = New CGridEX
   Set mCArray_EquipStatus = New CGrdArray
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me)
   Call initGrid
   Call LoadDataEquipStatus
   ctlPrintFile.Enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo
   
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   cboModelType.Clear
   cboModelType.AddItem SP_DESC1
   cboModelType.AddItem SP_DESC2
   cboModelType.AddItem SP_DESC3
   cboModelType.listindex = 0
   
   Call InitCombo_FlagForJob(cboFlagForJob, maFlagForJob)
   If cboFlagForJob.ListCount > 0 Then
      cboFlagForJob.listindex = 0
   End If
   chkFlagInvert.value = 1
   chkFlagInvert.value = 0
   
   mskMachineID.Mask = GetDohMask
   mskOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME
   mOrgId = gUser.ORG_ID
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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
Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลผู้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขทะเบียน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
   m_TotalWidth = 22

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   'grdData.ColumnAutoResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function GetOrg() As Boolean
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
   
   strTemp = ReplaceMask(mskOrgCode.Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode.Text = strOrgCode & "-" & strOrgSubCode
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
   mOrgId = SASDGetValue(gSASc, rcode, "ORG_ID")
   txtOrgName.Text = strData
   
   GetOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function


Private Sub SelectOrg()
On Error GoTo ErrHandle

   Dim frm As frmEMSS815
   Set frm = New frmEMSS815
   
   frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   frm.gSCREEN_ID = "frmEMSS815"
   frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   frm.gService_Type = gUser.Org_Level
   frm.show vbModal
   If Not frm.SelectCancel Then
      mOrgId = frm.gOrg_ID
      mOrgCode = frm.gOrg_Code
      mOrgSubCode = frm.gORG_SUBCODE
      mOrgName = frm.gOrg_Name
      mskOrgCode.Text = mOrgCode & "-" & mOrgSubCode
      txtOrgName.Text = mOrgName
   End If
   Unload frm
      
   Me.Enabled = True
   If mskOrgCode.Enabled Then
      mskOrgCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectOrg")
   err.Raise gErrhandler.LastErrNo, "SelectOrg", gErrhandler.LastErrMsg
End Sub

Private Function ValidateOrgCode() As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String

   ValidateOrgCode = False
   
   If mskOrgCode.Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode.Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, "หน่วยงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode.Enabled Then
         mskOrgCode.SetFocus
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS391 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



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

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   
   txtOrgName.Text = ""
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

   If KeyAscii = vbKeyReturn Then
      If Not ValidateOrgCode Then
         GoTo BEFORE_EXIT
      End If
      If Not GetOrg Then
         Me.Enabled = True
         If mskOrgCode.Enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      Me.Enabled = True
      If mskOrgCode.Enabled Then
         Call SetHighLightMaskEdBox(mskOrgCode)
      End If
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
   If lngCode <> 0 Then
      If lngCode = RET_DATA_NOT_FOUND Then
         gDetail = strMsg
         MsgBox GetMsg(No_Data_Found, "รหัสประเภทเครื่องจักรกล"), vbExclamation
      Else
         gDetail = strMsg
         MsgBox GetMsg(Load_Data_Fail), vbExclamation
      End If
      GoTo BEFORE_EXIT
   End If
   
   'If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
   '   GoTo BEFORE_EXIT
   'End If
   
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
