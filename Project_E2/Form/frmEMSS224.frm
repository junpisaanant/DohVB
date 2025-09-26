VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS224 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7170
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11760
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7170
   ScaleWidth      =   11760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   33
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   11
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   34
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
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
      Left            =   10245
      TabIndex        =   12
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1785
      Left            =   120
      TabIndex        =   15
      Top             =   30
      Width           =   11505
      Begin VB.CommandButton cmdEng_id_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6615
         Style           =   1  'Graphical
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_id_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6615
         Style           =   1  'Graphical
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2595
         Style           =   1  'Graphical
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1350
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   7095
         Style           =   1  'Graphical
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   1350
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_id_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2130
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdEng_id_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2130
         Style           =   1  'Graphical
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10095
         TabIndex        =   8
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10095
         TabIndex        =   9
         Top             =   630
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtEng_id_From 
         Height          =   315
         Left            =   1410
         TabIndex        =   2
         Top             =   630
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtEng_name_From 
         Height          =   315
         Left            =   2490
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   630
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtPR_type_code 
         Height          =   315
         Left            =   1410
         TabIndex        =   4
         Top             =   990
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtOrg_name_From 
         Height          =   315
         Left            =   2490
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   270
         Width           =   2595
         _ExtentX        =   4577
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1410
         TabIndex        =   6
         Top             =   1350
         Width           =   1140
         _ExtentX        =   2011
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
         Left            =   5895
         TabIndex        =   7
         Top             =   1350
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_name_To 
         Height          =   315
         Left            =   6975
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   270
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtEng_id_To 
         Height          =   315
         Left            =   5895
         TabIndex        =   3
         Top             =   630
         Width           =   675
         _ExtentX        =   1191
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
      Begin EMS.SmartTextBox txtEng_name_To 
         Height          =   315
         Left            =   6975
         TabIndex        =   30
         TabStop         =   0   'False
         Top             =   630
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtPR_type_name 
         Height          =   315
         Left            =   5895
         TabIndex        =   5
         Top             =   990
         Width           =   3675
         _ExtentX        =   6482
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
      Begin MSMask.MaskEdBox mskOrg_code_To 
         Height          =   300
         Left            =   5895
         TabIndex        =   1
         Top             =   270
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_code_From 
         Height          =   300
         Left            =   1410
         TabIndex        =   0
         Top             =   270
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อกลุ่มประเภท"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4470
         TabIndex        =   32
         Top             =   1020
         Width           =   1395
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5595
         TabIndex        =   31
         Top             =   675
         Width           =   270
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5595
         TabIndex        =   26
         Top             =   315
         Width           =   270
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   915
         TabIndex        =   23
         Top             =   1395
         Width           =   360
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5610
         TabIndex        =   22
         Top             =   1395
         Width           =   255
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานผู้เช่า"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   75
         TabIndex        =   21
         Top             =   315
         Width           =   1260
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   675
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มประเภท"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   990
         Width           =   1170
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Top             =   6600
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4620
      Left            =   90
      TabIndex        =   13
      Top             =   1875
      Width           =   11550
      _ExtentX        =   20373
      _ExtentY        =   8149
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS224.frx":0000
      Column(2)       =   "frmEMSS224.frx":0178
      Column(3)       =   "frmEMSS224.frx":02DC
      Column(4)       =   "frmEMSS224.frx":043C
      Column(5)       =   "frmEMSS224.frx":0598
      Column(6)       =   "frmEMSS224.frx":0700
      Column(7)       =   "frmEMSS224.frx":083C
      Column(8)       =   "frmEMSS224.frx":09A4
      Column(9)       =   "frmEMSS224.frx":0B04
      Column(10)      =   "frmEMSS224.frx":0C5C
      Column(11)      =   "frmEMSS224.frx":0D88
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS224.frx":0EC8
      FormatStyle(2)  =   "frmEMSS224.frx":0FA8
      FormatStyle(3)  =   "frmEMSS224.frx":1104
      FormatStyle(4)  =   "frmEMSS224.frx":11B4
      FormatStyle(5)  =   "frmEMSS224.frx":1268
      FormatStyle(6)  =   "frmEMSS224.frx":1340
      FormatStyle(7)  =   "frmEMSS224.frx":13F8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS224.frx":1418
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7620
      Top             =   6630
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS224"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS224"
Private Const SCREEN_ID = "EMSS224"
Private Const TITLE_NAME = "สืบค้นประวัติการขอเช่าเครื่องจักรกลเอกชนของหน่วยงาน"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mDOH_ID As String

Private mORG_ID_FROM As String
Private mORG_ID_TO As String

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const CONST_COL_COUNT = 15
Private Const CONST_ORG_NAME = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_PR_EQ_TYPE_CODE = 2
Private Const CONST_PR_EQ_IND_NAME = 3
Private Const CONST_PR_RENT_TYPE_NAME = 4

Private Const CONST_EQ_TYPE_NAME = 5
Private Const CONST_PR_EQ_TYPE_NAME = 6
Private Const CONST_BEGIN_DATE = 7
Private Const CONST_RATE_RENT = 8
Private Const CONST_DOC_NO = 9
Private Const CONST_CAUSE = 10
Private Const CONST_END_DATE = 11
Private Const CONST_RENT_ORG_ID = 12
Private Const CONST_PR_EQ_IND_CODE = 13
Private Const CONST_PR_RENT_TYPE_CODE = 14


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
   Else
      cmdToFile.Enabled = False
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
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDate(0).Name Or obj.Name = mskDate(1).Name Then
            obj.Text = gConstMskDate
         Else
            obj.Text = gConstOrgFormat
         End If
      End If
   Next
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))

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
Private Sub cmdEng_id_From_Click()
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
         txtEng_id_From.Text = frm.gId
         txtEng_name_From.Text = frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdEng_id_To_Click()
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
         txtEng_id_To.Text = frm.gId
         txtEng_name_To.Text = frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_To_Click")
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

Private Sub cmdOrg_id_From_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg_code_From.Text = Format_Org(sData)
      txtOrg_name_From.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_To_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS229
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS229
   frm.gService_Type = "D"
   frm.gAmphur_Level = "N"
   frm.gStatus = "Y"
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrg_code_To.Text = Format_Org(sData)
      txtOrg_name_To.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS224

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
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

   Call MycmdSearch_Click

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
Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then mArray.Clear: mGridEX.Rebind: GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   cmdPrint.Enabled = True
   Frame3.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   DoEvents
   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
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

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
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
   Call InitGrid
   mskOrg_code_From.Mask = gConstOrg
   mskOrg_code_To.Mask = gConstOrg
   
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False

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
   'Set frmEMSS128 = Nothing
   Set frmEMSS224 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มสภาพ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มประเภท", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่า", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 2, jgexAlignLeft)
   
   m_TotalWidth = 19

   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)

   Call mGridEX.InitObject(GridDetail, mArray, , False)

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
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind

   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E2_SrhPrivateRent", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_SrhPrivateRent" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_SrhPrivateRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
         pData(CONST_RENT_ORG_ID) = pDataReturn(0)
         pData(CONST_ORG_NAME) = pDataReturn(1)
         pData(CONST_EQ_TYPE_CODE) = pDataReturn(2)
         pData(CONST_EQ_TYPE_NAME) = pDataReturn(3)
         pData(CONST_PR_EQ_TYPE_CODE) = pDataReturn(4)
         pData(CONST_PR_EQ_TYPE_NAME) = pDataReturn(5)
         pData(CONST_PR_EQ_IND_CODE) = pDataReturn(6)
         pData(CONST_PR_EQ_IND_NAME) = pDataReturn(7)
         pData(CONST_PR_RENT_TYPE_CODE) = pDataReturn(8)
         pData(CONST_PR_RENT_TYPE_NAME) = pDataReturn(9)
         pData(CONST_BEGIN_DATE) = UserDateToThai(pDataReturn(10))
         pData(CONST_END_DATE) = UserDateToThai(pDataReturn(11))
         pData(CONST_RATE_RENT) = Format$(val(pDataReturn(12)), "#,##0.00")
         pData(CONST_DOC_NO) = pDataReturn(13)
         pData(CONST_CAUSE) = pDataReturn(14)
      mArray.Add pData
   Next i

   mGridEX.Rebind

   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & lngRowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function AddVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sDOH_ID As String
Dim sEQ_TYPE_CODE_FROM As String
Dim sEQ_TYPE_CODE_TO As String
Dim sPR_EQ_TYPE_CODE As String
Dim sPR_EQ_TYPE_NAME As String
Dim sPR_EQ_TYPE_NAME_LIKE As String
Dim sRENT_ORG_CODE_FROM As String: Dim sRENT_ORG_CODE_TO As String
Dim sBEGIN_DATE As String
Dim sEND_DATE As String

' วันที่เริ่มเช่า
'END_DATE วันเช่าหลังสุด

Dim sFormat As String

   AddVarData = False
   
   sRENT_ORG_CODE_FROM = ""
   sRENT_ORG_CODE_TO = ""

   sEQ_TYPE_CODE_FROM = ""
   sEQ_TYPE_CODE_TO = ""
   sPR_EQ_TYPE_CODE = ""
   sPR_EQ_TYPE_NAME = ""
   sPR_EQ_TYPE_NAME_LIKE = ""
   sBEGIN_DATE = ""
   sEND_DATE = ""
   
   If mskOrg_code_From.Text <> gConstOrgFormat Then sRENT_ORG_CODE_FROM = Format_Org(Trim$(mskOrg_code_From.Text), False)
   If mskOrg_code_To.Text <> gConstOrgFormat Then sRENT_ORG_CODE_TO = Format_Org(Trim$(mskOrg_code_To.Text), False)
   If Trim$(txtEng_id_From.Text) <> "" Then sEQ_TYPE_CODE_FROM = Trim$(txtEng_id_From.Text)
   If Trim$(txtEng_id_To.Text) <> "" Then sEQ_TYPE_CODE_TO = Trim$(txtEng_id_To.Text)

   If Trim$(txtPR_type_code.Text) <> "" Then sPR_EQ_TYPE_CODE = Trim$(txtPR_type_code.Text)
   
   If Trim$(txtPR_type_name.Text) <> "" Then
      sPR_EQ_TYPE_NAME = ReplaceStarWithPercent(Trim$(txtPR_type_name.Text), sPR_EQ_TYPE_NAME_LIKE)
   End If

   If mskDate(0).Text <> gConstMskDate Then sBEGIN_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   If mskDate(1).Text <> gConstMskDate Then sEND_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   If mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then sEND_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))


   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(sRENT_ORG_CODE_FROM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE_FROM", sRENT_ORG_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sRENT_ORG_CODE_TO) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE_TO", sRENT_ORG_CODE_TO) Then GoTo BEFORE_EXIT
   End If

   If Trim$(sEQ_TYPE_CODE_FROM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", sEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sEQ_TYPE_CODE_TO) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", sEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sPR_EQ_TYPE_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", sPR_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sPR_EQ_TYPE_NAME) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_NAME_LIKE", sPR_EQ_TYPE_NAME_LIKE) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_NAME", sPR_EQ_TYPE_NAME) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sBEGIN_DATE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "BEGIN_DATE", sBEGIN_DATE) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sEND_DATE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "END_DATE", sEND_DATE) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT

   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function
Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
Dim i As Long
Dim sFormat As String
Dim sRENT_ORG_CODE_FROM As String
Dim sRENT_ORG_CODE_TO As String

   Validate_Data = False



   If Trim$(mskOrg_code_From.Text) = gConstOrgFormat And Trim$(mskOrg_code_To.Text) = gConstOrgFormat _
      And Trim$(mskDate(0).Text) = gConstMskDate And Trim$(mskDate(1).Text) = gConstMskDate _
      And Trim$(txtEng_id_From.Text) = "" And Trim$(txtEng_id_To.Text) = "" _
      And Trim$(txtPR_type_code.Text) = "" And Trim$(txtPR_type_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus
      GoTo BEFORE_EXIT
   End If


   If Trim$(mskOrg_code_From.Text) <> gConstOrgFormat Then
      If Not Validate_Org(mskOrg_code_From, , Label11.Caption) Then mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code_From, Label11.Caption, sOrg_name, sOrg_ID) Then mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name_From.Text = sOrg_name
      mORG_ID_FROM = sOrg_ID
   End If

   If Trim$(mskOrg_code_To.Text) <> gConstOrgFormat Then
      If Not Validate_Org(mskOrg_code_To, , Label5.Caption) Then mLock.UnlockUI: If mskOrg_code_To.Enabled Then mskOrg_code_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code_To, Label5.Caption, sOrg_name, sOrg_ID) Then mLock.UnlockUI: If mskOrg_code_To.Enabled Then mskOrg_code_To.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name_To.Text = sOrg_name
      mORG_ID_TO = sOrg_ID
   End If

   If Trim$(mskOrg_code_To.Text) <> gConstOrgFormat Then
      If Trim$(mskOrg_code_From.Text) = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยสังกัดจาก", vbNewLine & "กรุณาใส่หน่วยสังกัดเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      sRENT_ORG_CODE_FROM = Format_Org(Trim$(mskOrg_code_From.Text), False)
      sRENT_ORG_CODE_TO = Format_Org(Trim$(mskOrg_code_To.Text), False)
      If val(sRENT_ORG_CODE_FROM) > val(sRENT_ORG_CODE_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยสังกัดถึง", vbNewLine & "กรุณาใส่หน่วยสังกัดเริ่มต้นน้อยกว่าหรือเท่ากับหน่วยสังกัดสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If mskOrg_code_To.Enabled Then mskOrg_code_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtEng_id_From.Text) <> "" Then
      If Not ValidateEng_id_From Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEng_id_To.Text) <> "" Then
      If Not ValidateEng_id_To Then GoTo BEFORE_EXIT
      If Trim$(txtEng_id_From.Text) = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกลจาก", vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(txtEng_id_From.Text) > val(txtEng_id_To.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกลถึง", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(txtPR_type_code.Text) <> "" Then
      If Not IsNumeric(txtPR_type_code.Text) Or Len(Trim$(txtPR_type_code.Text)) < 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label3.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtPR_type_code.Enabled Then txtPR_type_code.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(0), "วันที่เริ่มใช่", True) Then
         mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If mskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(1), "วันที่สิ้นสุด", True) Then
         mLock.UnlockUI: If mskDate(1).Enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(0).Text <> gConstMskDate And mskDate(1).Text <> gConstMskDate Then
      If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "วันที่เริ่มใช้", "วันที่สิ้นสุด") Then
         mLock.UnlockUI: If mskDate(0).Enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(Index))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_From_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEng_name_From.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_From_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id_From)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_id_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtEng_id_From.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id_From Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEng_id_From() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEng_id_From = False

   If Not Validate_Engid(txtEng_id_From.Text, "รหัสเครื่องจักรกลจาก") Then
      mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id_From.Text, sEngName, "รหัสเครื่องจักรกลจาก") Then
      mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtEng_name_From.Text = sEngName
   
   ValidateEng_id_From = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id_From")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id_From", gErrhandler.LastErrMsg
End Function
Private Sub txtEng_id_To_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEng_name_To.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEng_id_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_id_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtEng_id_To.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id_To Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEng_id_To() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEng_id_To = False

   If Not Validate_Engid(txtEng_id_To.Text, "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id_To.Text, sEngName, "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtEng_name_To.Text = sEngName
   
   ValidateEng_id_To = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id_To")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id_To", gErrhandler.LastErrMsg
End Function
Private Sub mskOrg_code_From_Change()
On Error GoTo ErrHandle

   txtOrg_name_From.Text = ""
   mORG_ID_FROM = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_From_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg_code_From)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg_code_From.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code_From, , Label11.Caption) Then mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code_From, Label11.Caption, sOrg_name, sOrg_ID) Then mLock.UnlockUI: If mskOrg_code_From.Enabled Then mskOrg_code_From.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name_From.Text = sOrg_name
      mORG_ID_FROM = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_To_Change()
On Error GoTo ErrHandle
   txtOrg_name_To.Text = ""
   mORG_ID_TO = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_To_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg_code_To)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg_code_From.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code_To, , Label5.Caption) Then mLock.UnlockUI: If mskOrg_code_To.Enabled Then mskOrg_code_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code_To, Label5.Caption, sOrg_name, sOrg_ID) Then mLock.UnlockUI: If mskOrg_code_To.Enabled Then mskOrg_code_To.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name_To.Text = sOrg_name
      mORG_ID_TO = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPR_type_code_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPR_type_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPR_type_code_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPR_type_code)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPR_type_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPR_type_name_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPR_type_name_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPR_type_name_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPR_type_name)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPR_type_name_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
