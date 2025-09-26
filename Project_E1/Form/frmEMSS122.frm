VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS122 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1380
      TabIndex        =   34
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   18
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   17
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1290
         TabIndex        =   35
         Top             =   180
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   19
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1800
      Left            =   45
      TabIndex        =   20
      Top             =   30
      Width           =   11625
      Begin VB.CommandButton cmdMake_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2400
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10140
         TabIndex        =   13
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10140
         TabIndex        =   14
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdOrgid_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdEngid_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdEngid_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2400
         Style           =   1  'Graphical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgid_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2400
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin EMS.SmartTextBox txtMake_name 
         Height          =   315
         Left            =   2760
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   990
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtRunning_Num 
         Height          =   315
         Left            =   1500
         TabIndex        =   11
         Top             =   1350
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtModel 
         Height          =   315
         Left            =   6060
         TabIndex        =   10
         Top             =   990
         Width           =   3990
         _ExtentX        =   7038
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
      Begin EMS.SmartTextBox txtYear_Produce 
         Height          =   315
         Left            =   4365
         TabIndex        =   12
         Top             =   1350
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtEngid_From 
         Height          =   315
         Left            =   1500
         TabIndex        =   0
         Top             =   270
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtEngName_From 
         Height          =   315
         Left            =   2760
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   270
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtMake_id 
         Height          =   315
         Left            =   1500
         TabIndex        =   8
         Top             =   990
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   2760
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   630
         Width           =   2835
         _ExtentX        =   5001
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtEngid_To 
         Height          =   315
         Left            =   6060
         TabIndex        =   2
         Top             =   270
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtEngName_To 
         Height          =   315
         Left            =   7320
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   270
         Width           =   2730
         _ExtentX        =   4815
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7320
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   630
         Width           =   2730
         _ExtentX        =   4815
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin MSMask.MaskEdBox MskOrgid_from 
         Height          =   300
         Left            =   1500
         TabIndex        =   4
         Top             =   630
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskOrgid_To 
         Height          =   300
         Left            =   6060
         TabIndex        =   6
         Top             =   630
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblMake 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   33
         Top             =   990
         Width           =   1290
      End
      Begin VB.Label lblRunning 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "Running Number"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   135
         TabIndex        =   32
         Top             =   1350
         Width           =   1275
      End
      Begin VB.Label lblModel 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่น"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5760
         TabIndex        =   31
         Top             =   990
         Width           =   255
      End
      Begin VB.Label lblYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี ค.ศ. ที่ผลิต"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3420
         TabIndex        =   30
         Top             =   1350
         Width           =   915
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5700
         TabIndex        =   29
         Top             =   630
         Width           =   255
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5640
         TabIndex        =   28
         Top             =   270
         Width           =   315
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   165
         TabIndex        =   27
         Top             =   270
         Width           =   1245
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   26
         Top             =   630
         Width           =   1320
      End
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4560
      Left            =   45
      TabIndex        =   15
      Top             =   1875
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   8043
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS122.frx":0000
      Column(2)       =   "frmEMSS122.frx":0158
      Column(3)       =   "frmEMSS122.frx":027C
      Column(4)       =   "frmEMSS122.frx":0388
      Column(5)       =   "frmEMSS122.frx":04C4
      Column(6)       =   "frmEMSS122.frx":05C8
      Column(7)       =   "frmEMSS122.frx":06F4
      Column(8)       =   "frmEMSS122.frx":0824
      Column(9)       =   "frmEMSS122.frx":0960
      Column(10)      =   "frmEMSS122.frx":0A98
      Column(11)      =   "frmEMSS122.frx":0BD8
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS122.frx":0CF0
      FormatStyle(2)  =   "frmEMSS122.frx":0DD0
      FormatStyle(3)  =   "frmEMSS122.frx":0F2C
      FormatStyle(4)  =   "frmEMSS122.frx":0FDC
      FormatStyle(5)  =   "frmEMSS122.frx":1090
      FormatStyle(6)  =   "frmEMSS122.frx":1168
      FormatStyle(7)  =   "frmEMSS122.frx":1220
      ImageCount      =   0
      PrinterProperties=   "frmEMSS122.frx":1240
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7485
      Top             =   6585
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS122"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'(Bug) 20/01/2005 Nung ORG_CODE_TO ผิด
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS122"
Private Const SCREEN_ID = "EMSS122"
Private Const TITLE_NAME = "สืบค้นราคาเครื่องจักรกลตามรหัสเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "Text (*.txt)|*.txt"

Private BUDGET_EQUIP_TYPE As String
Private ENG_ID_FROM As String
Private ENG_ID_TO As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String


Private Const CONST_DOH_NO = 0
Private Const CONST_Org_Name = 1
Private Const CONST_LICENSE_NUM = 2
Private Const CONST_LICENSE_DATE = 3
Private Const CONST_EQ_MAKE_NAME1 = 4
Private Const CONST_EQ_MODEL_NAME1 = 5
Private Const CONST_CHASSIS_NUM = 6
Private Const CONST_EQ_MAKE_NAME2 = 7
Private Const CONST_EQ_MODEL_NAME2 = 8
Private Const CONST_ENGINE_CUR_NUM = 9
Private Const CONST_COST = 10
Private Const CONST_COL_COUNT = 11

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
   Else
      cmdToFile.enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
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

   Call ClearField
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   If txtEngid_From.enabled Then
      mLock.UnlockUI
      txtEngid_From.SetFocus
   End If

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

Private Sub cmdEngid_From_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngid_From.Text = frm.gId
         txtEngName_From.Text = frm.gDesc
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEngid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEngid_To_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngid_To.Text = frm.gId
         txtEngName_To.Text = frm.gDesc
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEngid_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS130
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS130
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtMake_id.Text = frm.gBrandId
      txtMake_name.Text = frm.gBrandName
   End If
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(MskOrgid_from, txtOrgName_From)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(MskOrgid_To, txtOrgName_To)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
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

'#############  Load Form Preview ################
   Load frmPreview
      
   Set mClsReport = New clsRptEMSS122

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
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

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT:
   End If
   
   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.enabled = False
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      mLock.UnlockUI
      GridDetail.SetFocus
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      cmdToFile.enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS122 = Nothing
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = gConstOrgFormat
      End If
   Next
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   mLock.UnlockUI
   txtEngid_From.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType 'gSelectBudget
   MskOrgid_from.Mask = gConstOrg
   MskOrgid_To.Mask = gConstOrg
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS122 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
'   txtEngName_From.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If MskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(MskOrgid_from, , "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: MskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(MskOrgid_from, txtOrgName_From, "หน่วยงานต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: MskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
'   txtEngName_From.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If MskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(MskOrgid_To, , "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: MskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(MskOrgid_To, txtOrgName_To, "หน่วยงานต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: MskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_Change()
On Error GoTo ErrHandle

   txtEngName_From.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngid_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngid_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngid_From, txtEngName_From, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   txtEngName_To.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngid_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngid_To, txtEngName_To, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_Change()
On Error GoTo ErrHandle

   txtMake_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMake_id)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMake_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtMake_id.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMake_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtModel)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrgName_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'txtOrgName_To.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtOrgName_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Num_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRunning_Num_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRunning_Num)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Num_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Produce_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Produce_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle
Dim frm As frmEMSS138
Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   'Output Data
'   mNew_Org_id = ""
'   mNew_Org_id = gSASc.SASDGetValue(rcode, "ORG_ID")
   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function ValidateMake_id() As Boolean
On Error GoTo ErrHandle
ValidateMake_id = False

   If txtMake_id.Locked = True Then ValidateMake_id = True: GoTo BEFORE_EXIT

   If Trim$(txtMake_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMake.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtMake_id.Text) Or Len(Trim$(txtMake_id.Text)) <> 3 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblMake.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataMake_id Then
      mLock.UnlockUI
      txtMake_id.SetFocus
      GoTo BEFORE_EXIT
   End If
      
ValidateMake_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMake_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMake_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataMake_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim sBrandId As String

   LoadDataMake_id = False
   
   sBrandId = Trim$(txtMake_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sBrandId) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipMake", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipMake" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipMake", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblMake.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   txtMake_name.Text = gSaSc.SASDGetValue(rcode, "EQ_MAKE_NAME")


   LoadDataMake_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateData()
On Error GoTo ErrHandle
   ValidateData = False
   
   ENG_ID_FROM = Trim$(txtEngid_From.Text)
   ENG_ID_TO = Trim$(txtEngid_To.Text)
   ORG_ID_FROM = Trim$(MskOrgid_from.Text)
   ORG_ID_TO = Trim$(MskOrgid_To.Text)

   If ENG_ID_FROM = "" And ENG_ID_TO = "" _
      And ORG_ID_FROM = gConstOrgFormat And ORG_ID_TO = gConstOrgFormat _
      And Trim$(txtMake_id.Text) = "" And Trim$(txtModel.Text) = "" _
      And Trim$(txtRunning_Num.Text) = "" And Trim$(txtYear_Produce.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEngid_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '******************ENG_ID***************'
   If ENG_ID_FROM <> "" Then
      If Not ValidateEng_id(txtEngid_From, txtEngName_From, lblEngId.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   If ENG_ID_TO <> "" Then
      If Not ValidateEng_id(txtEngid_To, txtEngName_To, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If ENG_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngid_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(ENG_ID_FROM) > val(ENG_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngid_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************ORG_ID***************'
   If ORG_ID_FROM <> gConstOrgFormat Then
      If Right$(MskOrgid_from.Text, 2) = "__" Then MskOrgid_from.Text = Mid$(MskOrgid_from.Text, 1, 3) & "-00"
      If Not Validate_Org(MskOrgid_from, , lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: MskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(MskOrgid_from, txtOrgName_From, lblOrgId.Caption & "เริ่มต้น") Then mLock.UnlockUI: MskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If
   If ORG_ID_TO <> gConstOrgFormat Then
      If Right$(MskOrgid_To.Text, 2) = "__" Then MskOrgid_To.Text = Mid$(MskOrgid_To.Text, 1, 3) & "-00"
      If Not Validate_Org(MskOrgid_To, , lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: MskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(MskOrgid_To, txtOrgName_To, lblOrgId.Caption & "สิ้นสุด") Then mLock.UnlockUI: MskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If ORG_ID_FROM = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrgId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         MskOrgid_from.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(Replace$(ORG_ID_FROM, "-", "")) > val(Replace$(ORG_ID_TO, "-", "")) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblOrgId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         MskOrgid_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Trim$(txtMake_id.Text) <> "" Then
      If Not ValidateMake_id Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRunning_Num.Text) <> "" Then
      If Not IsNumeric(txtRunning_Num.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRunning.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRunning_Num.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Trim$(txtYear_Produce.Text) <> "" Then 'ปี
      If Not IsNumeric(txtYear_Produce.Text) Or Len(txtYear_Produce.Text) <> 4 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear_Produce.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
      
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validatedata")
   Err.Raise gErrhandler.LastErrNo, "Validatedata", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จดทะเบียน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขตัวรถ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องยนต์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องยนต์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา", 2, jgexAlignRight)

   m_TotalWidth = 30
      
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridDetail, mArray, , True)
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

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
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long, lRows As Long, lCols As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc

   Call AddVarData(pSASD)
   
   If Not CallService(gSaSc, "E1_SrhEquipCost", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

     
   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      Call GetParam(sData, lCols, bEOF) 'eq_con_id
      Call GetParam(sData, lCols, bEOF) 'EQ_MAKE_CODE1
      pData(CONST_EQ_MAKE_NAME1) = GetParam(sData, lCols, bEOF)
      Call GetParam(sData, lCols, bEOF) 'EQ_MODEL_CODE
      pData(CONST_EQ_MODEL_NAME1) = GetParam(sData, lCols, bEOF)
      pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, bEOF))
      Call GetParam(sData, lCols, bEOF) 'eq_make_code
      Call GetParam(sData, lCols, bEOF) 'ORG_CODE
      pData(CONST_Org_Name) = GetParam(sData, lCols, bEOF)
      pData(CONST_LICENSE_NUM) = GetParam(sData, lCols, bEOF)
      pData(CONST_LICENSE_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      pData(CONST_CHASSIS_NUM) = GetParam(sData, lCols, bEOF)
      pData(CONST_EQ_MAKE_NAME2) = GetParam(sData, lCols, bEOF)
      pData(CONST_EQ_MODEL_NAME2) = GetParam(sData, lCols, bEOF)
      pData(CONST_ENGINE_CUR_NUM) = GetParam(sData, lCols, bEOF)
      pData(CONST_COST) = Format_Number(GetParam(sData, lCols, bEOF))
      
      mArray.Add pData
      If bEOF Then Exit For
   Next lRows

   mGridEX.Rebind

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sEng_From As String
Dim sEng_To As String
Dim sOrg_From As String
Dim sOrg_To As String
Dim sMake As String
Dim sModel As String
Dim sModel_like As String
Dim sRunning As String
Dim sYear As String
   
    
   sEng_From = Trim$(txtEngid_From.Text)
   sEng_To = Trim$(txtEngid_To.Text)
      
'      If Len(sEng_From) <> 0 And Len(sEng_To) = 0 Then sEng_To = sEng_From
'      If Len(sEng_From) = 0 And Len(sEng_To) <> 0 Then sEng_From = sEng_To
   
   If Trim$(MskOrgid_from.Text) <> gConstOrgFormat Then
      sOrg_From = Format_Org(Trim$(MskOrgid_from.Text), False)
   Else
      sOrg_From = ""
   End If
   If Trim$(MskOrgid_To.Text) <> gConstOrgFormat Then
      sOrg_To = Format_Org(Trim$(MskOrgid_To.Text), False)
   Else
      sOrg_To = ""
   End If
'      If Len(sOrg_From) <> 0 And Len(sOrg_To) = 0 Then sOrg_To = sOrg_From
'      If Len(sOrg_From) = 0 And Len(sOrg_To) <> 0 Then sOrg_From = sOrg_To

   sMake = Trim$(txtMake_id.Text)
   sModel = ReplaceStarWithPercent(Trim$(txtModel.Text), sModel_like)
   sRunning = Trim$(txtRunning_Num.Text)
   sYear = Trim$(txtYear_Produce.Text)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "2") Then GoTo BEFORE_EXIT
   If Len(sEng_From) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_FROM", sEng_From) Then GoTo BEFORE_EXIT
   End If
   If Len(sEng_To) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE_TO", sEng_To) Then GoTo BEFORE_EXIT
   End If
   If Len(sOrg_From) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", sOrg_From) Then GoTo BEFORE_EXIT
   End If
   If Len(sOrg_To) > 0 Then
'(Bug) 20/01/2005 Nung ORG_CODE_TO ผิด
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", sOrg_To) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sMake) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MAKE_CODE", sMake) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sRunning) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_NUM", sRunning) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_NAME_LIKE", sModel_like) Then GoTo BEFORE_EXIT
   If Trim$(sModel) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "EQ_MODEL_NAME", sModel) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sYear) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "MFG_YEAR", sYear) Then GoTo BEFORE_EXIT
   End If
   If Trim$(BUDGET_EQUIP_TYPE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function

Private Sub txtYear_Produce_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear_Produce)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Produce_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

