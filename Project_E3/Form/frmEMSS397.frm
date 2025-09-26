VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS397 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9060
   ClientLeft      =   2400
   ClientTop       =   705
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9060
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1545
      Left            =   60
      TabIndex        =   16
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9960
         TabIndex        =   12
         Top             =   600
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9960
         TabIndex        =   11
         Top             =   240
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1275
         Left            =   60
         TabIndex        =   17
         Top             =   180
         Width           =   9855
         Begin VB.CommandButton cmdEQ_Type 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3045
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   840
            Width           =   360
         End
         Begin VB.CommandButton cmdEQ_Type 
            Caption         =   "..."
            Height          =   330
            Index           =   1
            Left            =   6930
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   840
            Width           =   360
         End
         Begin VB.ComboBox cboFlagOwnerRepair 
            Height          =   315
            ItemData        =   "frmEMSS397.frx":0000
            Left            =   6390
            List            =   "frmEMSS397.frx":000D
            Style           =   2  'Dropdown List
            TabIndex        =   2
            Top             =   120
            Width           =   3435
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6930
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   480
            Width           =   360
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   3045
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   480
            Width           =   360
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   7320
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   480
            Width           =   2475
            _ExtentX        =   4366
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
            Left            =   3435
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   480
            Width           =   2385
            _ExtentX        =   4207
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
         Begin EMS.SmartTextBox txtEq_TypeCode 
            Height          =   315
            Index           =   1
            Left            =   6270
            TabIndex        =   9
            Top             =   840
            Width           =   645
            _ExtentX        =   1138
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
         Begin EMS.SmartTextBox txtEq_TypeName 
            Height          =   315
            Index           =   1
            Left            =   7320
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   840
            Width           =   2475
            _ExtentX        =   4366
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
         Begin EMS.SmartTextBox txtEq_TypeCode 
            Height          =   315
            Index           =   0
            Left            =   2340
            TabIndex        =   7
            Top             =   840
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
         Begin EMS.SmartTextBox txtEq_TypeName 
            Height          =   315
            Index           =   0
            Left            =   3435
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   840
            Width           =   2385
            _ExtentX        =   4207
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
            Left            =   2340
            TabIndex        =   1
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   2340
            TabIndex        =   3
            Top             =   480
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
            Left            =   6270
            TabIndex        =   5
            Top             =   480
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ซ่อมเอง/หน่วยงานอื่นซ่อมให้"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   3210
            TabIndex        =   27
            Top             =   180
            Width           =   3075
         End
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   930
            TabIndex        =   25
            Top             =   120
            Width           =   1335
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภทเครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   0
            Left            =   30
            TabIndex        =   24
            Top             =   870
            Width           =   2220
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   5940
            TabIndex        =   23
            Top             =   870
            Width           =   255
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Index           =   1
            Left            =   5940
            TabIndex        =   20
            Top             =   510
            Width           =   255
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้ทำแผน จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   60
            TabIndex        =   19
            Top             =   510
            Width           =   2205
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   390
      Left            =   10230
      TabIndex        =   14
      Top             =   6600
      Width           =   1335
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4545
      Left            =   120
      TabIndex        =   0
      Top             =   1590
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8017
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS397.frx":0049
      Column(2)       =   "frmEMSS397.frx":0179
      Column(3)       =   "frmEMSS397.frx":02A9
      Column(4)       =   "frmEMSS397.frx":03E5
      Column(5)       =   "frmEMSS397.frx":0509
      Column(6)       =   "frmEMSS397.frx":063D
      Column(7)       =   "frmEMSS397.frx":0791
      Column(8)       =   "frmEMSS397.frx":08BD
      Column(9)       =   "frmEMSS397.frx":09E5
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS397.frx":0B01
      FormatStyle(2)  =   "frmEMSS397.frx":0BE1
      FormatStyle(3)  =   "frmEMSS397.frx":0D3D
      FormatStyle(4)  =   "frmEMSS397.frx":0DED
      FormatStyle(5)  =   "frmEMSS397.frx":0EA1
      FormatStyle(6)  =   "frmEMSS397.frx":0F79
      ImageCount      =   0
      PrinterProperties=   "frmEMSS397.frx":1031
   End
   Begin EMS.SmartTextBox txtSum 
      Height          =   315
      Left            =   10350
      TabIndex        =   15
      Top             =   6210
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   556
      Alignment       =   1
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
   Begin EMS.uEMSPrintSearch ctlPrintToFile 
      Height          =   495
      Left            =   120
      TabIndex        =   13
      Top             =   6570
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   873
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "รวมทั้งหมด"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   9210
      TabIndex        =   26
      Top             =   6210
      Width           =   1095
   End
End
Attribute VB_Name = "frmEMSS397"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS397"
Private Const FORM_TITLE = "การสืบค้นติดตามความคืบหน้าการซ่อมปรับปรุงสภาพ"
Private mScreenNo As String

Dim mRowCount As Long
Private mLock As clsLockUI

Private Const C_COLUMN = 9

Private Const C_ORG_CODE_SCODE = 0
Private Const C_ORG_NAME = 1
Private Const C_DOH_NO = 2
Private Const C_EQ_MAKE_MODEL = 3
Private Const C_START_REPAIR_DATE = 4
Private Const C_END_REPAIR_DATE = 5
Private Const C_REPAIR_EXPENSE = 6
Private Const C_PART_EXPENSE = 7
Private Const C_SUM_EXPENSE = 8

Private mAGrd As CgrdArray
Private mGrdEx As CGridEX

Private mSum As Double

Private Sub cboFlagOwnerRepair_Click()
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboFlagOwnerRepair_Click")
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



   If cboFlagOwnerRepair.ListCount > 0 Then
      cboFlagOwnerRepair.listindex = 0
   End If
   txtOrgName(0).Text = ""
   txtOrgName(1).Text = ""
   txtEq_TypeCode(0).Text = ""
   txtEq_TypeCode(1).Text = ""
   txtBudgetYear.Text = ""
   mskOrgCode(0).Text = gConstOrgFormat
   mskOrgCode(1).Text = gConstOrgFormat
   txtSum.Text = ""
       
   mAGrd.Clear
   mGrdEx.Rebind
   
   ctlPrintToFile.enabled = False
   ctlPrintToFile.ClearField
   
   mLock.UnlockUI
   If txtBudgetYear.enabled Then txtBudgetYear.SetFocus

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

If mAGrd.ItemCount > 0 Then
   mAGrd.Clear
   mGrdEx.Rebind
End If

txtSum.Text = ""
ctlPrintToFile.enabled = False
ctlPrintToFile.ClearField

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

   Dim Frm As frmEMSS814

   Set Frm = New frmEMSS814
   Frm.gCase = gConstCaseTYPE_MACHINE
   Frm.gSCREEN_ID = "EMSS814"
   Frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
   Load Frm
   If Frm.gLoadForm Then
      Frm.show vbModal
      If Frm.gConfirm Then
         txtEq_TypeCode(index).Text = Frm.gEQ_TYPE_CODE
         txtEq_TypeName(index).Text = Frm.gEQ_TYPE_NAME
      End If
   End If
   Unload Frm
   
   Me.enabled = True
   If txtEq_TypeCode(index).enabled Then
      txtEq_TypeCode(index).SetFocus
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

Private Sub cmdOrg_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mskOrgCode(index).tag = Frm.gOrg_ID
      mskOrgCode(index).Text = Frm.gOrg_Code & "-" & Frm.gORG_SUBCODE
      txtOrgName(index).Text = Frm.gOrg_Name
   End If
   Unload Frm
      
   Me.enabled = True
   If mskOrgCode(index).enabled Then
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim sYear As String
Dim sOrg_From As String, sOrg_To As String

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCode(0).Text) <> gConstOrgAddressFormat And _
      Trim$(mskOrgCode(1).Text) <> gConstOrgAddressFormat Then
      sOrg_From = Format_OrgAddress(mskOrgCode(0).Text, False)
      sOrg_To = Format_OrgAddress(mskOrgCode(1).Text, False)
   Else
      sOrg_From = ""
      sOrg_To = ""
   End If
   sYear = Trim$(txtBudgetYear.Text)
   If Not ConfirmUpdate_ToDB(sYear, sOrg_From, sOrg_To) Then GoTo BEFORE_EXIT
   
   If Not E5_SrhPlanRepair Then
      GoTo BEFORE_EXIT
   End If

   ctlPrintToFile.enabled = True
   
   If mAGrd.ItemCount > 0 Then
      txtSum.Text = Format_Number(str(mSum), 2, True)
   Else
      txtSum.Text = ""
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

Private Function ConfirmUpdate_ToDB(ByVal sYear As String, ByVal sOrg_From As String, ByVal sOrg_To As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim i As Long, lngCount As Long
Dim sData As String, sMsg As String
Dim sThaiDetail As String
Dim mServiceName As String

ConfirmUpdate_ToDB = False
sMsg = "ไม่สามารถประมวลผลซ่อมปรับปรุงสภาพได้"


pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
If Trim$(sOrg_From) <> "" And Trim$(sOrg_To) <> "" Then
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_FROM", sOrg_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE_SCODE_TO", sOrg_To) Then GoTo BEFORE_EXIT
End If

mServiceName = "E5_UpdActualPlan"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
   GoTo BEFORE_EXIT
End If

If rcode <= 0 Then
   Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
   Call EndProgram
   GoTo BEFORE_EXIT
End If

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) >= RET_DATA_NOT_FOUND Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   sMsg = sMsg & "เนื่องจาก" & vbNewLine & "ไม่พบข้อมูลเครื่องจักรกล"
   ConfirmUpdate_ToDB = True
   'Call GetResMsg(0, sMsg, sData, vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
   
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sThaiDetail = gSASc.SASDGetValue(rcode, RET_MSG_TH)
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(0, sMsg, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

ConfirmUpdate_ToDB = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmUpdate_ToDB")
   err.Raise gErrhandler.LastErrNo, "ConfirmUpdate_ToDB", gErrhandler.LastErrMsg
End Function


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

Private Sub SETUI()
On Error GoTo ErrHandle

   
   cboFlagOwnerRepair.Clear
   Call cboFlagOwnerRepair.AddItem("ทุกประเภท")
   Call cboFlagOwnerRepair.AddItem("ซ่อมเอง")
   Call cboFlagOwnerRepair.AddItem("หน่วยงานอื่นซ่อม")
   If cboFlagOwnerRepair.ListCount > 0 Then
      cboFlagOwnerRepair.listindex = 0
   End If
   ctlPrintToFile.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGridDetail()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(grdData, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 4, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มซ่อม", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ซ่อมเสร็จ", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าจ้างซ่อม", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าอะไหล่", 3, jgexAlignRight)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวม", 4, jgexAlignRight)
m_TotalWidth = 22

Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

Set mAGrd = New CgrdArray
Set mGrdEx = New CGridEX
Call mAGrd.init(C_COLUMN)
Call mGrdEx.InitObject(grdData, mAGrd, , False)
mGrdEx.AutoSortColumn = False
mGrdEx.NotColumnResize = True


'   Dim jsCol As JSColumn
'   Call mAGrd.init(C_COLUMN)
'   Call mGrdEx.InitObject(grdData, mAGrd, , False)
'   mAGrd.Clear
'   mGrdEx.Rebind
'   mGrdEx.Prompt_Clear
'   mGrdEx.ColumnFormat(C_START_REPAIR_DATE + 1) = cfDate
'   mGrdEx.ColumnFormat(C_END_REPAIR_DATE + 1) = cfDate
'   mGrdEx.ColumnFormat(C_PART_EXPENSE + 1) = cfNumberFloat
'   mGrdEx.ColumnFormat(C_REPAIR_EXPENSE + 1) = cfNumberFloat
'   mGrdEx.ColumnFormat(C_SUM_EXPENSE + 1) = cfNumberFloat
'
'   Set jsCol = grdData.Columns(C_START_REPAIR_DATE + 1)
'   jsCol.TextAlignment = jgexAlignCenter
'
'   Set jsCol = grdData.Columns(C_END_REPAIR_DATE + 1)
'   jsCol.TextAlignment = jgexAlignCenter
'
'   Set jsCol = grdData.Columns(C_PART_EXPENSE + 1)
'   jsCol.TextAlignment = jgexAlignRight
'
'   Set jsCol = grdData.Columns(C_REPAIR_EXPENSE + 1)
'   jsCol.TextAlignment = jgexAlignRight
'
'   Set jsCol = grdData.Columns(C_SUM_EXPENSE + 1)
'   jsCol.TextAlignment = jgexAlignRight

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGridDetail")
   err.Raise gErrhandler.LastErrNo, "InitGridDetail", gErrhandler.LastErrMsg
End Sub


Private Sub ctlPrinttoFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim pCondition As String
   Dim separateChar As String
   separateChar = ""
   If Len(Trim$(txtBudgetYear.Text)) > 0 Then
      pCondition = pCondition & separateChar & lblBudgetYear.Caption & " " & txtBudgetYear.Text
      separateChar = ","
   End If
   If Len(Trim$(txtOrgName(0).Text)) > 0 Then
      pCondition = pCondition & separateChar & lblOrg(0).Caption & ":" & mskOrgCode(0).Text & " " & txtOrgName(0).Text
      separateChar = ","
   End If
   If Len(Trim$(txtOrgName(1).Text)) > 0 Then
      pCondition = pCondition & lblOrg(1).Caption & " " & mskOrgCode(1).Text & " " & txtOrgName(1).Text
      separateChar = ","
   End If
   
'################# BooBoo ADDED WAIT FOR RUNNING SERVICE AND TESTING #################
   If Len(Trim$(txtOrgName(0).Text)) > 0 And Len(Trim$(txtOrgName(1).Text)) Then
      pCondition = pCondition & separateChar & vbCrLf
   Else
      pCondition = pCondition & separateChar
   End If
'#####################################################################################
   
   If Len(Trim$(txtEq_TypeCode(0).Text)) > 0 Then
      pCondition = pCondition & lblEqType(0).Caption & ":" & txtEq_TypeCode(0).Text & " " & txtEq_TypeName(0).Text
      separateChar = ","
   End If
   
   If Len(Trim$(txtEq_TypeCode(1).Text)) > 0 Then
      pCondition = pCondition & " " & separateChar & lblEqType(1).Caption & " " & txtEq_TypeCode(1).Text & " " & txtEq_TypeName(1).Text
   End If
   
   ctlPrintToFile.ReportCondition = pCondition
   
   ctlPrintToFile.UseDefault = False
   ctlPrintToFile.FontSize = 12 '8
   ctlPrintToFile.MarginLeft = 700
   ctlPrintToFile.MarginRight = 700
   ctlPrintToFile.GridData = grdData
   ctlPrintToFile.DGrd = mGrdEx
   ctlPrintToFile.GridArr = mAGrd
   ctlPrintToFile.ReportName = FORM_TITLE
   ctlPrintToFile.SCREEN_NO = mScreenNo
   ctlPrintToFile.PrintColumn = C_COLUMN
   ctlPrintToFile.HeaderFormat = "^6|^14|^9|^16|^7|^7|^11|^11|^14;"
   Call ctlPrintToFile.ReadyPrint
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrinttoFile_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE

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
   Call InitForm_Style(Me, True, True)
   Call InitGridDetail
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   ctlPrintToFile.SCREEN_NO = mScreenNo
   Call SETUI
   
   ctlPrintToFile.enabled = False
   
   txtBudgetYear.Text = gUser.Default_Budget_Year
   mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.ORG_NAME
   mskOrgCode(0).tag = gUser.ORG_ID
            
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
   Set mLock = Nothing
   Set mAGrd = Nothing
   Set mGrdEx = Nothing
   
   Set frmEMSS397 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function E5_SrhPlanRepair() As Boolean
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
   
   Dim strDate0 As String
   Dim strDate1 As String
   Dim strOrgCode0 As String
   Dim strOrgCode1 As String
   Dim strTypeCode0 As String
   Dim strTypeCode1 As String
   Dim lngSumRec As Long
   Dim in_FLAG As String
   
   E5_SrhPlanRepair = False
If cboFlagOwnerRepair.listindex = 1 Then
   in_FLAG = "Y"
ElseIf cboFlagOwnerRepair.listindex = 2 Then
   in_FLAG = "N"
End If
   strServiceName = "E5_SrhPlanRepair"

   mAGrd.Clear
   mGrdEx.Rebind
   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_YEAR", txtBudgetYear.Text) Then
      GoTo BEFORE_EXIT
   End If

   If cboFlagOwnerRepair.listindex > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_OWNER_REPAIR", in_FLAG) Then
         GoTo BEFORE_EXIT
      End If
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
   If Len(Trim$(strOrgCode0)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_SCODE_FROM", strOrgCode0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Len(Trim$(strOrgCode1)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_SCODE_TO", strOrgCode1) Then
         GoTo BEFORE_EXIT
      End If
   End If
   strTypeCode0 = Trim$(txtEq_TypeCode(0).Text)
   strTypeCode1 = Trim$(txtEq_TypeCode(1).Text)
   If Len(strTypeCode0) > 0 And Len(strTypeCode1) = 0 Then
      strTypeCode1 = strTypeCode0
   End If
   If Len(Trim$(strTypeCode0)) > 0 Then
      If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", strTypeCode0) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Len(Trim$(strTypeCode1)) > 0 Then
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
   
   If lngRetCode > 0 Then GoTo BEFORE_EXIT

   mSum = 0
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(C_COLUMN - 1) As String
   ReDim aStart(C_COLUMN - 1) As Long
   ReDim aString(C_COLUMN - 1) As String
   ReDim aEof(C_COLUMN - 1) As Boolean

   For i = 0 To C_COLUMN - 1
      aStart(i) = 1
   Next i
   aString(C_ORG_CODE_SCODE) = SASDGetValue(gSASc, lngSout, "ORG_CODE_SCODE")
   aString(C_ORG_NAME) = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   aString(C_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(C_EQ_MAKE_MODEL) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_MODEL")
   aString(C_START_REPAIR_DATE) = SASDGetValue(gSASc, lngSout, "START_REPAIR_DATE")
   aString(C_END_REPAIR_DATE) = SASDGetValue(gSASc, lngSout, "END_REPAIR_DATE")
   aString(C_REPAIR_EXPENSE) = SASDGetValue(gSASc, lngSout, "REPAIR_EXPENSE")
   aString(C_PART_EXPENSE) = SASDGetValue(gSASc, lngSout, "PART_EXPENSE")

   For i = 0 To lngRecordCount - 1
      pData(C_ORG_CODE_SCODE) = Format_OrgAddress(GetParam(aString(C_ORG_CODE_SCODE), aStart(C_ORG_CODE_SCODE), aEof(C_ORG_CODE_SCODE)), True)
      pData(C_ORG_NAME) = GetParam(aString(C_ORG_NAME), aStart(C_ORG_NAME), aEof(C_ORG_NAME))
      pData(C_DOH_NO) = Format_Machine(GetParam(aString(C_DOH_NO), aStart(C_DOH_NO), aEof(C_DOH_NO)), True)
      pData(C_EQ_MAKE_MODEL) = GetParam(aString(C_EQ_MAKE_MODEL), aStart(C_EQ_MAKE_MODEL), aEof(C_EQ_MAKE_MODEL))
      pData(C_START_REPAIR_DATE) = GetParam(aString(C_START_REPAIR_DATE), aStart(C_START_REPAIR_DATE), aEof(C_START_REPAIR_DATE))
      pData(C_START_REPAIR_DATE) = ThaiDate(pData(C_START_REPAIR_DATE), True)
      pData(C_END_REPAIR_DATE) = GetParam(aString(C_END_REPAIR_DATE), aStart(C_END_REPAIR_DATE), aEof(C_END_REPAIR_DATE))
      pData(C_END_REPAIR_DATE) = ThaiDate(pData(C_END_REPAIR_DATE), True)
      pData(C_REPAIR_EXPENSE) = GetParam(aString(C_REPAIR_EXPENSE), aStart(C_REPAIR_EXPENSE), aEof(C_REPAIR_EXPENSE))
      pData(C_PART_EXPENSE) = GetParam(aString(C_PART_EXPENSE), aStart(C_PART_EXPENSE), aEof(C_PART_EXPENSE))
      pData(C_SUM_EXPENSE) = val(pData(C_PART_EXPENSE)) + val(pData(C_REPAIR_EXPENSE))
      mSum = mSum + CDbl(pData(C_SUM_EXPENSE))
      pData(C_REPAIR_EXPENSE) = Format_Number(pData(C_REPAIR_EXPENSE), 2, True)
      pData(C_PART_EXPENSE) = Format_Number(pData(C_PART_EXPENSE), 2, True)
      pData(C_SUM_EXPENSE) = Format_Number(pData(C_SUM_EXPENSE), 2, True)
      
      If Not mAGrd.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mGrdEx.Rebind
   
   E5_SrhPlanRepair = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "E5_SrhPlanRepair")
   err.Raise gErrhandler.LastErrNo, "E5_SrhPlanRepair", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim IsFromSetFocus As Boolean
   ValidateData = False

   If Not Validate_Year(txtBudgetYear, True) Then
      mLock.UnlockUI
      If txtBudgetYear.enabled Then txtBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrgCode(0).enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtEq_TypeCode(0), txtEq_TypeCode(1), txtEq_TypeName(0), txtEq_TypeName(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If txtEq_TypeCode(0).enabled Then txtEq_TypeCode(0).SetFocus
      Else
         If txtEq_TypeCode(1).enabled Then txtEq_TypeCode(1).SetFocus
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

Private Sub mskOrgCode_Change(index As Integer)
On Error GoTo ErrHandle

   txtOrgName(index).Text = ""
   mskOrgCode(index).tag = ""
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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode(index) Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrg(index) Then
      Me.enabled = True
      If mskOrgCode(index).enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.enabled = True
   If mskOrgCode(index).enabled Then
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
   mskOrgCode(index).tag = SASDGetValue(gSASc, rcode, "ORG_ID")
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
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", Trim$(txtEq_TypeCode(index).Text)) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Call SASDGet_Return(gSASc, lngSout, lngCode, strMsg)
   
   If Not SASDShow_Return_Get(gSASc, lngSout, , , True) Then
      GoTo BEFORE_EXIT
   End If
   
   txtEq_TypeName(index).Text = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   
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
   
   If mskOrgCode(index).Text <> gConstOrgAddressFormat Then
      strOrg = ReplaceMask(mskOrgCode(index).Text)
      If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
         MsgBox GetMsg(Invalid_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If mskOrgCode(index).enabled Then
            mskOrgCode(index).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function

Private Sub txtBudgetYear_Change()
On Error GoTo ErrHandle

Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtBudgetYear_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtBudgetYear)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtBudgetYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEQ_TypeCode_Change(index As Integer)
On Error GoTo ErrHandle

   txtEq_TypeName(index).Text = ""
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

   Call SetHighLightTextBox(txtEq_TypeCode(index))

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

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtEq_TypeCode(index).Text)) = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_TypeCode(txtEq_TypeCode(index), txtEq_TypeName(index), "รหัสประเภทเครื่องจักรกล", True) Then
      Me.enabled = True
      If txtEq_TypeCode(index).enabled Then
         txtEq_TypeCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEquipType(index) Then
      GoTo BEFORE_EXIT
      Me.enabled = True
      If txtEq_TypeCode(index).enabled Then
         txtEq_TypeCode(index).SetFocus
      End If
   End If
   
   Me.enabled = True
   If txtEq_TypeCode(index).enabled Then
      Call SetHighLightTextBox(txtEq_TypeCode(index))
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

