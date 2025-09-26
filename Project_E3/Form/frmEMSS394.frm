VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS394 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6960
   ClientLeft      =   4095
   ClientTop       =   2115
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   60
      TabIndex        =   12
      Top             =   6420
      Width           =   8355
      _ExtentX        =   14737
      _ExtentY        =   873
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Enabled         =   0   'False
      Height          =   300
      Left            =   120
      TabIndex        =   24
      Top             =   6600
      Visible         =   0   'False
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   1515
      Left            =   60
      TabIndex        =   14
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9900
         TabIndex        =   10
         Top             =   300
         Width           =   1215
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9900
         TabIndex        =   11
         Top             =   660
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   1275
         Left            =   90
         TabIndex        =   15
         Top             =   180
         Width           =   9855
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2430
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   900
            Width           =   300
         End
         Begin VB.CommandButton cmdEq_Type 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   6540
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   900
            Width           =   300
         End
         Begin VB.ComboBox cboFlagForJob 
            Height          =   315
            ItemData        =   "frmEMSS394.frx":0000
            Left            =   1740
            List            =   "frmEMSS394.frx":0010
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   180
            Width           =   2745
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7080
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   180
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9240
            Style           =   1  'Graphical
            TabIndex        =   5
            Top             =   180
            Width           =   300
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   6540
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   540
            Width           =   300
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2430
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   540
            Width           =   300
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   6870
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   540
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
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   540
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
            Left            =   5820
            TabIndex        =   2
            Top             =   180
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
            Left            =   7980
            TabIndex        =   4
            Top             =   180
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
            Left            =   5820
            TabIndex        =   9
            Top             =   900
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
            Left            =   6870
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   900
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
            TabIndex        =   8
            Top             =   900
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
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   900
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
            TabIndex        =   6
            Top             =   540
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
            Left            =   5820
            TabIndex        =   7
            Top             =   540
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสประเภท เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   405
            Left            =   390
            TabIndex        =   33
            Top             =   840
            Width           =   1305
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5520
            TabIndex        =   32
            Top             =   900
            Width           =   255
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หล่อลื่น/ซ่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   825
            TabIndex        =   25
            Top             =   210
            Width           =   870
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปิดงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Index           =   0
            Left            =   4980
            TabIndex        =   23
            Top             =   210
            Width           =   795
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   7755
            TabIndex        =   22
            Top             =   210
            Width           =   180
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5520
            TabIndex        =   21
            Top             =   540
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
            TabIndex        =   20
            Top             =   540
            Width           =   1260
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10350
      TabIndex        =   13
      Top             =   6450
      Width           =   1185
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4455
      Left            =   60
      TabIndex        =   0
      Top             =   1560
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   7858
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
      Column(1)       =   "frmEMSS394.frx":0055
      Column(2)       =   "frmEMSS394.frx":017D
      Column(3)       =   "frmEMSS394.frx":0285
      Column(4)       =   "frmEMSS394.frx":03B9
      Column(5)       =   "frmEMSS394.frx":04F5
      Column(6)       =   "frmEMSS394.frx":0619
      Column(7)       =   "frmEMSS394.frx":0761
      Column(8)       =   "frmEMSS394.frx":0889
      Column(9)       =   "frmEMSS394.frx":09AD
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS394.frx":0AA1
      FormatStyle(2)  =   "frmEMSS394.frx":0B81
      FormatStyle(3)  =   "frmEMSS394.frx":0CDD
      FormatStyle(4)  =   "frmEMSS394.frx":0D8D
      FormatStyle(5)  =   "frmEMSS394.frx":0E41
      FormatStyle(6)  =   "frmEMSS394.frx":0F19
      ImageCount      =   0
      PrinterProperties=   "frmEMSS394.frx":0FD1
   End
   Begin EMS.SmartTextBox txtSum 
      Height          =   315
      Left            =   10320
      TabIndex        =   26
      Top             =   6060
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
      MaxLength       =   15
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
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "รวมทั้งหมด"
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   9180
      TabIndex        =   27
      Top             =   6060
      Width           =   1095
   End
End
Attribute VB_Name = "frmEMSS394"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Const CONST_COL_COUNT = 12

Private Const CONST_ORG_CODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_EQ_TYPE_CODE = 2
Private Const CONST_DOH_NO = 3
Private Const CONST_EQ_MAKE_CODE = 4
Private Const CONST_EQ_MODEL_CODE = 5
Private Const CONST_SUM_PETROL = 6
Private Const CONST_SUM_PART = 7
Private Const CONST_SUM_LABOUR = 8
Private Const CONST_SUM_PRIVATE = 9
Private Const CONST_SUM_EMERGENCY = 10
Private Const CONST_SUM_ALL = 11

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSum As Double
Private mOrgId(1) As String
Private mOrgCode(1) As String
Private mOrgSubCode(1) As String
Private mOrgName(1) As String
Private maFlagForJob() As String

Private mFlagForJobDesc As String
Private mDateFrom As String
Private mDateTo As String
Private mOrgFrom As String
Private mOrgTo As String
Private mEqTypeFrom As String
Private mEqTypeTo As String

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS394"
Private Const TITLE_NAME = "สืบค้นสรุปค่าใช้จ่ายแยกตามรายการ"
Private mLock As clsLockUI

Private Sub cboFlagForJob_Click()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboFlagForJob_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   If cboFlagForJob.ListCount > 0 Then
      cboFlagForJob.listindex = 0
   End If
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtOrgName(0).Text = ""
   txtOrgName(1).Text = ""
   txtEq_TypeCode(0).Text = ""
   txtEq_TypeCode(1).Text = ""
   mskOrgCode(0).Text = gConstOrgFormat
   mskOrgCode(1).Text = gConstOrgFormat
     
   Call ClearGrid
   ctlPrintFile.ClearField
   txtSum.Text = ""
   
   Me.enabled = True
   If cboFlagForJob.enabled Then
      cboFlagForJob.SetFocus
   End If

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

   mCArray.Clear
   mCGridEx.Rebind
'   grdData.ColumnAutoResize = True
   ctlPrintFile.ClearField
   txtSum.Text = ""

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
      mOrgId(index) = Frm.gOrg_ID
      mOrgCode(index) = Frm.gOrg_Code
      mOrgSubCode(index) = Frm.gORG_SUBCODE
      mskOrgCode(index).Text = mOrgCode(index) & "-" & mOrgSubCode(index)
      mOrgName(index) = Frm.gOrg_Name
      txtOrgName(index).Text = mOrgName(index)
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Errcode As Long
   Dim mClsReport As clsReport
   Dim strModelType As String
   Dim strOrg As String
   
   Set mClsReport = New clsRptEMSF394
 
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.CGridArray = mCArray
   Set mClsReport.VSPrinter = frmPreview.mSVSP

   Call mClsReport.AddParam(mFlagForJobDesc, "FLAG_FOR_JOB_DESC")
   Call mClsReport.AddParam(mDateFrom, "DATE_FORM")
   Call mClsReport.AddParam(mDateTo, "DATE_TO")
   Call mClsReport.AddParam(mOrgFrom, "ORG_FROM")
   Call mClsReport.AddParam(mOrgTo, "ORG_TO")
   Call mClsReport.AddParam(mEqTypeFrom, "EQ_TYPE_FROM")
   Call mClsReport.AddParam(mEqTypeTo, "EQ_TYPE_TO")
      
'############# Preview Report ################
   If Not mClsReport.Previews(Errcode) Then GoTo BEFORE_EXIT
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
         Me.enabled = True
         If mskOrgCode(0).enabled Then
            mskOrgCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If mskOrgCode(1).Text <> gConstOrgAddressFormat And Len(txtOrgName(1).Text) = 0 Then
      If Not GetOrg(1) Then
         Me.enabled = True
         If mskOrgCode(1).enabled Then
            mskOrgCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtEq_TypeCode(0).Text) > 0 And Len(txtEq_TypeName(0).Text) = 0 Then
      If Not GetEquipType(0) Then
         Me.enabled = True
         If txtEq_TypeName(0).enabled Then
            txtEq_TypeName(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtEq_TypeCode(1).Text) > 0 And Len(txtEq_TypeName(1).Text) = 0 Then
      If Not GetEquipType(1) Then
         Me.enabled = True
         If txtEq_TypeName(1).enabled Then
            txtEq_TypeName(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If Not SearchRepairExp Then
      GoTo BEFORE_EXIT
   End If
   
   ctlPrintFile.enabled = True

   If mCArray.ItemCount > 0 Then
      cmdPrint.enabled = True
      txtSum.Text = Format$(mSum, "#,##0.00")
   Else
      cmdPrint.enabled = False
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

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   Me.enabled = True
   If mskDate(index).enabled Then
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

   Call InitCombo_FlagForJob(cboFlagForJob, maFlagForJob)
   If cboFlagForJob.ListCount > 0 Then
      cboFlagForJob.listindex = 0
   End If
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   mskOrgCode(0).Mask = gConstOrgAddressMask
   mskOrgCode(1).Mask = gConstOrgAddressMask

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์ฯ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท" & vbCrLf & "เครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าน้ำมัน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าอะไหล่", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าแรงงาน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าจ้าง", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซ่อมเร่งด่วน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวม", 2, jgexAlignRight)

   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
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

   If mCArray.ItemCount = 0 Then
      mFlagForJobDesc = cboFlagForJob.List(cboFlagForJob.listindex)
      mDateFrom = mskDate(0).Text
      mDateTo = mskDate(1).Text
      mOrgFrom = mskOrgCode(0).Text & " " & txtOrgName(0).Text
      mOrgTo = mskOrgCode(1).Text & " " & txtOrgName(1).Text
      mEqTypeFrom = Trim$(txtEq_TypeCode(0).Text)
      mEqTypeTo = Trim$(txtEq_TypeCode(1).Text)
   End If

   separateChar = ""
   
   If Len(mFlagForJobDesc) > 0 Then
      pCondition = pCondition & separateChar & mFlagForJobDesc
      separateChar = ", "
   End If
   
   If mDateFrom <> gConstMskDate Then
      pCondition = pCondition & separateChar & "วันที่ปิดงาน " & mDateFrom
      If mDateTo <> gConstMskDate Then
         pCondition = pCondition & " ถึง " & mDateTo
      End If
      separateChar = ", "
   End If
   
   If Trim$(mOrgFrom) <> "" And Trim$(mDateFrom) <> gConstMskDate Then
      pCondition = pCondition & separateChar & vbCrLf
   End If
   
   If Trim$(mOrgFrom) <> gConstOrgAddressFormat Then
      pCondition = pCondition & " ศูนย์เครื่องจักรกล " & mOrgFrom
      If Trim$(mOrgTo) <> gConstOrgAddressFormat Then
         pCondition = pCondition & " ถึง " & mOrgTo
      End If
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
   ctlPrintFile.UseDefault = True
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mCGridEx
   ctlPrintFile.GridArr = mCArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = mScreenNo
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^8|^16|^8|^12|^6|^6|^8|^8|^8|^8|^8|^8;"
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
   Call InitGrid
   Call SETUI
   
   ctlPrintFile.enabled = False
   ctlPrintFile.SCREEN_NO = mScreenNo
   
   mskOrgCode(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.ORG_NAME
   mOrgId(0) = gUser.ORG_ID
            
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
   Set frmEMSS394 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchRepairExp() As Boolean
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
   Dim lngSumRec As Double

   SearchRepairExp = False

   strServiceName = "E3_SrhRepairExp"

   mCArray.Clear
   mCGridEx.Rebind
'   grdData.ColumnAutoResize = True

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FLAG_FOR_JOB", maFlagForJob(cboFlagForJob.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   If mskDate(0).Text <> gConstMskDate Then
      strDate0 = DateDMY2YMD(mskDate(0).Text)
   Else
      strDate0 = ""
   End If
   If Not SASDAddVar(gSASc, lngSin, "DATE_FROM", strDate0) Then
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
   If Not SASDAddVar(gSASc, lngSin, "DATE_TO", strDate1) Then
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
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_FROM", strOrgCode0) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE_TO", strOrgCode1) Then
      GoTo BEFORE_EXIT
   End If
   
   strTypeCode0 = Trim$(txtEq_TypeCode(0).Text)
   strTypeCode1 = Trim$(txtEq_TypeCode(1).Text)
   If Len(strTypeCode0) > 0 And Len(strTypeCode1) = 0 Then
      strTypeCode1 = strTypeCode0
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", strTypeCode0) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", strTypeCode1) Then
      GoTo BEFORE_EXIT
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
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean

   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i

   aString(CONST_ORG_CODE) = SASDGetValue(gSASc, lngSout, "ORG_CODE")
   aString(CONST_ORG_NAME) = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   aString(CONST_EQ_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "EQ_TYPE_CODE")
   aString(CONST_DOH_NO) = SASDGetValue(gSASc, lngSout, "DOH_NO")
   aString(CONST_EQ_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "EQ_MAKE_CODE")
   aString(CONST_EQ_MODEL_CODE) = SASDGetValue(gSASc, lngSout, "EQ_MODEL_CODE")
   aString(CONST_SUM_PETROL) = SASDGetValue(gSASc, lngSout, "SUM_PETROL")
   aString(CONST_SUM_PART) = SASDGetValue(gSASc, lngSout, "SUM_PART")
   aString(CONST_SUM_LABOUR) = SASDGetValue(gSASc, lngSout, "SUM_LABOUR")
   aString(CONST_SUM_PRIVATE) = SASDGetValue(gSASc, lngSout, "SUM_PRIVATE")
   aString(CONST_SUM_EMERGENCY) = SASDGetValue(gSASc, lngSout, "SUM_EMERGENCY")
   For i = 0 To lngRecordCount - 1

      pData(CONST_ORG_CODE) = GetParam(aString(CONST_ORG_CODE), aStart(CONST_ORG_CODE), aEof(CONST_ORG_CODE))
      pData(CONST_ORG_NAME) = GetParam(aString(CONST_ORG_NAME), aStart(CONST_ORG_NAME), aEof(CONST_ORG_NAME))
      pData(CONST_EQ_TYPE_CODE) = GetParam(aString(CONST_EQ_TYPE_CODE), aStart(CONST_EQ_TYPE_CODE), aEof(CONST_EQ_TYPE_CODE))
      pData(CONST_DOH_NO) = Format_Machine(GetParam(aString(CONST_DOH_NO), aStart(CONST_DOH_NO), aEof(CONST_DOH_NO)), True)
      pData(CONST_EQ_MAKE_CODE) = GetParam(aString(CONST_EQ_MAKE_CODE), aStart(CONST_EQ_MAKE_CODE), aEof(CONST_EQ_MAKE_CODE))
      pData(CONST_EQ_MODEL_CODE) = GetParam(aString(CONST_EQ_MODEL_CODE), aStart(CONST_EQ_MODEL_CODE), aEof(CONST_EQ_MODEL_CODE))
      pData(CONST_SUM_PETROL) = GetParam(aString(CONST_SUM_PETROL), aStart(CONST_SUM_PETROL), aEof(CONST_SUM_PETROL))
      pData(CONST_SUM_PART) = GetParam(aString(CONST_SUM_PART), aStart(CONST_SUM_PART), aEof(CONST_SUM_PART))
      pData(CONST_SUM_LABOUR) = GetParam(aString(CONST_SUM_LABOUR), aStart(CONST_SUM_LABOUR), aEof(CONST_SUM_LABOUR))
      pData(CONST_SUM_PRIVATE) = GetParam(aString(CONST_SUM_PRIVATE), aStart(CONST_SUM_PRIVATE), aEof(CONST_SUM_PRIVATE))
      pData(CONST_SUM_EMERGENCY) = GetParam(aString(CONST_SUM_EMERGENCY), aStart(CONST_SUM_EMERGENCY), aEof(CONST_SUM_EMERGENCY))
      lngSumRec = val(pData(CONST_SUM_PETROL)) + val(pData(CONST_SUM_PART)) + val(pData(CONST_SUM_LABOUR)) + val(pData(CONST_SUM_PRIVATE)) + val(pData(CONST_SUM_EMERGENCY))
      
      pData(CONST_SUM_PETROL) = Format$(pData(CONST_SUM_PETROL), "#,##0.00")
      pData(CONST_SUM_PART) = Format$(pData(CONST_SUM_PART), "#,##0.00")
      pData(CONST_SUM_LABOUR) = Format$(pData(CONST_SUM_LABOUR), "#,##0.00")
      pData(CONST_SUM_PRIVATE) = Format$(pData(CONST_SUM_PRIVATE), "#,##0.00")
      pData(CONST_SUM_EMERGENCY) = Format$(pData(CONST_SUM_EMERGENCY), "#,##0.00")
      pData(CONST_SUM_ALL) = Format$((lngSumRec), "#,##0.00")
      
      mSum = mSum + lngSumRec
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i
   
   mFlagForJobDesc = cboFlagForJob.List(cboFlagForJob.listindex)
   mDateFrom = mskDate(0).Text
   mDateTo = mskDate(1).Text
   mOrgFrom = mskOrgCode(0).Text & " " & txtOrgName(0).Text
   mOrgTo = mskOrgCode(1).Text & " " & txtOrgName(1).Text
   mEqTypeFrom = Trim$(txtEq_TypeCode(0).Text)
   mEqTypeTo = Trim$(txtEq_TypeCode(1).Text)

   mCGridEx.Rebind

   SearchRepairExp = True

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
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่เริ่มต้น", , True) Then
      Me.enabled = True
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึงวันที่", , False) Then
      Me.enabled = True
      If mskDate(1).enabled Then
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1).Text, "จากวันที่", "ถึงวันที่") Then
      Me.enabled = True
      If mskDate(0).enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), True, IsFromSetFocus) Then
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
   mOrgCode(index) = ""
   mOrgId(index) = ""
   mOrgName(index) = ""
   mOrgSubCode(index) = ""
   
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
   mOrgId(index) = SASDGetValue(gSASc, rcode, "ORG_ID")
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
   
   If mskOrgCode(index).Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskOrgCode(index).enabled Then
         mskOrgCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode(index).Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskOrgCode(index).enabled Then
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

   If KeyAscii <> 13 Then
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
      Me.enabled = True
      If txtEq_TypeCode(index).enabled Then
         txtEq_TypeCode(index).SetFocus
      End If
      GoTo BEFORE_EXIT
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
