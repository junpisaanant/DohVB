VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS214 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7200
   ClientLeft      =   1260
   ClientTop       =   2325
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7200
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   Begin GridEX20.GridEX GridDetail 
      Height          =   4665
      Left            =   120
      TabIndex        =   19
      Top             =   1860
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   8229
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
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS214.frx":0000
      Column(2)       =   "frmEMSS214.frx":013C
      Column(3)       =   "frmEMSS214.frx":0278
      Column(4)       =   "frmEMSS214.frx":03BC
      Column(5)       =   "frmEMSS214.frx":04F0
      Column(6)       =   "frmEMSS214.frx":0614
      Column(7)       =   "frmEMSS214.frx":074C
      Column(8)       =   "frmEMSS214.frx":088C
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS214.frx":09B8
      FormatStyle(2)  =   "frmEMSS214.frx":0A98
      FormatStyle(3)  =   "frmEMSS214.frx":0BF4
      FormatStyle(4)  =   "frmEMSS214.frx":0CA4
      FormatStyle(5)  =   "frmEMSS214.frx":0D58
      FormatStyle(6)  =   "frmEMSS214.frx":0E30
      FormatStyle(7)  =   "frmEMSS214.frx":0EE8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS214.frx":0F08
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   25
      Top             =   6570
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   20
      Top             =   6570
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1815
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   1
         Left            =   7230
         TabIndex        =   16
         Top             =   1365
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   0
         Left            =   2790
         TabIndex        =   13
         Top             =   1365
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2430
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6870
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1380
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5040
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   285
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2910
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   285
         Width           =   315
      End
      Begin VB.CommandButton cmdGroup_Rent 
         Caption         =   "..."
         Height          =   300
         Left            =   2430
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1005
         Width           =   315
      End
      Begin VB.CommandButton cmdEng_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2430
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   645
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10020
         TabIndex        =   18
         Top             =   645
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10020
         TabIndex        =   17
         Top             =   285
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Left            =   1740
         TabIndex        =   5
         Top             =   645
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Left            =   2790
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   645
         Width           =   5895
         _ExtentX        =   10398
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
      Begin EMS.SmartTextBox txtRent_group 
         Height          =   315
         Left            =   1740
         TabIndex        =   8
         Top             =   1005
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtRent_group_name 
         Height          =   315
         Left            =   2790
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   1005
         Width           =   5895
         _ExtentX        =   10398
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
         Left            =   1740
         TabIndex        =   1
         Top             =   285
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
         Left            =   3840
         TabIndex        =   3
         Top             =   285
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   0
         Left            =   1740
         TabIndex        =   11
         Top             =   1380
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "AAA-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   1
         Left            =   6180
         TabIndex        =   14
         Top             =   1380
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "AAA-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หน่วยงานต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   210
         TabIndex        =   31
         Top             =   1380
         Width           =   1485
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Left            =   5880
         TabIndex        =   30
         Top             =   1440
         Width           =   195
      End
      Begin VB.Label Label3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   3540
         TabIndex        =   29
         Top             =   285
         Width           =   255
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มค่าเช่า"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   900
         TabIndex        =   28
         Top             =   1005
         Width           =   795
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   480
         TabIndex        =   27
         Top             =   645
         Width           =   1215
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่หมดสัญญาเช่า"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   360
         TabIndex        =   26
         Top             =   285
         Width           =   1335
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6120
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   21
      Top             =   6480
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   22
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   23
         Top             =   180
         Width           =   4155
         _ExtentX        =   7329
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         Locked          =   -1  'True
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
   End
End
Attribute VB_Name = "frmEMSS214"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSS214"
Private Const SCREEN_ID = "EMSS214"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกลใกล้หมดสัญญาเช่า"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CONST_COL_COUNT = 9
Private Const CONST_COUNT = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQ_TYPE_NAME = 2
Private Const CONST_RENT_GROUP_NAME = 3
Private Const CONST_EQ_IND_DESC = 4
Private Const CONST_CON_EFF_DATE = 5
Private Const CONST_CON_END_DATE = 6
Private Const CONST_DOC_NO = 7
Private Const CONST_CON_EXP_DATE = 8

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
'      If TypeOf obj Is MaskEdBox Then
'         obj.Text = gConstMskDate
'      End If
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   mskOrg_code(0).Text = gConstOrgFormat
   mskOrg_code(1).Text = gConstOrgFormat
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   mLock.UnlockUI: If mskDate(0).enabled Then mskDate(0).SetFocus
   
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
Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set Frm = New frmEMSS129
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.Show vbModal
      If Not Frm.SelectCancel Then
         txtEng_id.Text = Frm.gId
         txtEng_name.Text = Frm.gDesc
         txtRent_group.Text = ""
         txtRent_group_name.Text = ""
      End If
   End If
   mLock.UnlockUI: If txtEng_id.enabled Then txtEng_id.SetFocus
   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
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
Private Sub cmdGroup_rent_Click()
On Error GoTo ErrHandle
Dim Frm As frmEMSS228
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateEng_id Then GoTo BEFORE_EXIT
   Set Frm = New frmEMSS228
   Frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   Load Frm
   If Not Frm.LoadFormCancel Then
      Frm.Show vbModal
      If Not Frm.SelectCancel Then
         txtRent_group.Text = Frm.RENT_GROUP_CODE
         txtRent_group_name.Text = Frm.RENT_GROUP_NAME
      End If
   End If
   mLock.UnlockUI: If txtRent_group.enabled Then txtRent_group.SetFocus
   Unload Frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdGroup_rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_Click(Index As Integer)
On Error GoTo ErrHandle
Dim Frm As frmEMSS229
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set Frm = New frmEMSS229
   'If chkOrg_int = Check_True Then Frm.gService_Type = "D" Else Frm.gService_Type = "E"
   Frm.gService_Type = "D"
   Frm.gAmphur_Level = "N"
   Frm.gStatus = "Y"
   Load Frm
   Frm.Show vbModal
   
   If Not Frm.SelectCancel Then
      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
      mskOrg_code(Index).Text = Format_Org(sData)
      txtOrg_name(Index).Text = Frm.gORG_NAME
      mskOrg_code(Index).tag = Frm.gORG_ID
   End If
   mLock.UnlockUI
   If mskOrg_code(0).enabled Then mskOrg_code(0).SetFocus
   Unload Frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_Click")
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

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS214

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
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
   If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.enabled = False: chkToFile.value = False: Frame3.enabled = False: GoTo BEFORE_EXIT
   cmdPrint.enabled = True
   Frame3.enabled = True
   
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
      txtToFile.Locked = True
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
   
   mskOrg_code(0).Mask = "AAA-##" 'gConstOrg
   mskOrg_code(1).Mask = "AAA-##" 'gConstOrg
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   cmdPrint.enabled = False
   cmdToFile.enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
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
   Set mArray = Nothing
   Set mGridEX = Nothing
   'Set frmEMSS129 = Nothing
   'Set frmEMSS229 = Nothing
   'Set frmEMSS228 = Nothing
   Set frmEMSS214 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEng_id() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEng_id = False

   If Not Validate_Engid(txtEng_id.Text, Label1.Caption) Then
      mLock.UnlockUI: If txtEng_id.enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id.Text, sEngName, Label1.Caption) Then
      mLock.UnlockUI: If txtEng_id.enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtEng_name.Text = sEngName
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function ValidateRent_Group() As Boolean
On Error GoTo ErrHandle
Dim sRent_name As String

   ValidateRent_Group = False
   
   If Not Validate_RentGroup(txtRent_group.Text, Label2.Caption) Then
      mLock.UnlockUI: If txtRent_group.enabled Then txtRent_group.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataRent_id(txtEng_id.Text, txtRent_group.Text, Label2.Caption, sRent_name) Then
      mLock.UnlockUI: If txtRent_group.enabled Then txtRent_group.SetFocus
      GoTo BEFORE_EXIT
   End If
   txtRent_group_name.Text = sRent_name
   
   ValidateRent_Group = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   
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

Private Sub mskOrg_code_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg_name(Index).Text = ""
  ' mORG_ID = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg_code(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskOrg_code_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sOrg_ID As String
Dim sSERVICE_OPTION As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg_code(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code(Index), , "หน่วยงานต้นสังกัด") Then mLock.UnlockUI: If mskOrg_code(Index).enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      'If chkOrg_int = Check_True Then sSERVICE_OPTION = "I" Else sSERVICE_OPTION = "E"
      sSERVICE_OPTION = "I"
      If Not LoadDataOrg(mskOrg_code(Index), "หน่วยงานต้นสังกัด", sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg_code(Index).enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(Index).Text = sOrg_name
     ' mORG_ID = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEng_id_Change()
On Error GoTo ErrHandle

   txtEng_name.Text = ""
   txtRent_group.Text = ""
   txtRent_group_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtEng_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRent_group_Change()
On Error GoTo ErrHandle

   txtRent_group_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_group_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRent_group_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtRent_group)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_group_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRent_group_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtRent_group.Text) = "" Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEng_id Then txtEng_name.Text = "":   GoTo BEFORE_EXIT
      If Not ValidateRent_Group Then txtRent_group_name.Text = "": GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_group_KeyDown")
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มค่าเช่า", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สภาพ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มเช่า", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันสิ้นสุดการเช่า", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ขอเช่า", 5, jgexAlignLeft)

   m_TotalWidth = 30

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
Dim Rowcount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E2_SrhEndRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
      blnFlagOverLimitRows = True
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   lngRowCount = val(sData)

   lngRowCount = SASDGetValue(gSASc, rcode, ROW_COUNT)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 0 To lngRowCount - 1
      Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pData(CONST_COUNT) = i + 1
      pData(CONST_DOH_NO) = Format_Machine(pDataReturn(1))
      pData(CONST_EQ_TYPE_NAME) = pDataReturn(3)
      pData(CONST_RENT_GROUP_NAME) = pDataReturn(5)
      pData(CONST_EQ_IND_DESC) = pDataReturn(7)
      pData(CONST_CON_EFF_DATE) = UserDateToThai(pDataReturn(8))
      pData(CONST_CON_END_DATE) = UserDateToThai(pDataReturn(10))
      pData(CONST_DOC_NO) = pDataReturn(11)
      pData(CONST_CON_EXP_DATE) = pDataReturn(9)
      mArray.Add pData
   Next i

   mGridEX.Rebind
   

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
Dim sEQ_TYPE_CODE As String: Dim sCON_EFF_DATE_TO As String
Dim sRENT_GROUP_CODE As String: Dim sCON_EFF_DATE_FROM As String
Dim sOrgFrom As String, sOrgTo As String

   AddVarData = False

   sCON_EFF_DATE_FROM = ""
   sCON_EFF_DATE_TO = ""
   
   sEQ_TYPE_CODE = Trim$(txtEng_id.Text)
   sRENT_GROUP_CODE = Trim$(txtRent_group.Text)

   If mskDate(0).Text <> gConstMskDate Then sCON_EFF_DATE_FROM = DateDMY2YMD(Trim$(mskDate(0).Text))
   If mskDate(1).Text <> gConstMskDate Then sCON_EFF_DATE_TO = DateDMY2YMD(Trim$(mskDate(1).Text))
   If mskDate(1).Text = gConstMskDate And mskDate(0).Text <> gConstMskDate Then sCON_EFF_DATE_TO = DateDMY2YMD(Trim$(mskDate(0).Text))
   
   If Trim$(mskOrg_code(0).Text) <> gConstOrgFormat Then
      sOrgFrom = Trim$(Replace$(mskOrg_code(0).Text, "-", ""))
   Else
      sOrgFrom = ""
   End If
   If Trim$(mskOrg_code(1).Text) <> gConstOrgFormat Then
      sOrgTo = Trim$(Replace$(mskOrg_code(1).Text, "-", ""))
   Else
      sOrgTo = ""
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Trim$(sEQ_TYPE_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sRENT_GROUP_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sCON_EFF_DATE_FROM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CON_EFF_DATE_FROM", sCON_EFF_DATE_FROM) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sCON_EFF_DATE_TO) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "CON_EFF_DATE_TO", sCON_EFF_DATE_TO) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OWNER_ORG_CODE_SUBCODE_FROM", sOrgFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "OWNER_ORG_CODE_SUBCODE_TO", sOrgTo) Then GoTo BEFORE_EXIT

   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function
Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim sOrg_name As String
   Dim sOrg_ID As String
   Dim sSERVICE_OPTION As String
   Dim pOrg_code_fr As String
   Dim pOrg_code_to As String

   Validate_Data = False
   
   If mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate _
      And Trim$(txtEng_id.Text) = "" And Trim$(txtRent_group.Text) = "" _
      And mskOrg_code(0).Text = gConstOrgFormat And mskOrg_code(1).Text = gConstOrgFormat _
      Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(0), "วันที่เริ่มสัญญาเช่า", True) Then
         mLock.UnlockUI: If mskDate(0).enabled Then mskDate(0).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not Validate_Date_MaskEd(mskDate(1), "วันที่สิ้นสุดสัญญาเช่า", True) Then
         mLock.UnlockUI: If mskDate(1).enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "วันที่เริ่มสัญญาเช่า", "วันที่สิ้นสุดสัญญาเช่า") Then
      mLock.UnlockUI: If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtEng_id.Text) <> "" Then
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtRent_group.Text) <> "" Then
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
      If Not ValidateRent_Group Then GoTo BEFORE_EXIT
   End If
   
   'If chkOrg_int = Check_True Then sSERVICE_OPTION = "I" Else sSERVICE_OPTION = "E"
   sSERVICE_OPTION = "I"
   If mskOrg_code(0).Text <> gConstOrgFormat Then
      If Not Validate_Org(mskOrg_code(0), , "หน่วยงานต้นสังกัดจาก") Then mLock.UnlockUI: If mskOrg_code(0).enabled Then mskOrg_code(0).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code(0), "หน่วยงานต้นสังกัดจาก", sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg_code(0).enabled Then mskOrg_code(0).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(0).Text = sOrg_name
      pOrg_code_fr = Replace$(mskOrg_code(0).Text, "-", "")
   End If
   If mskOrg_code(1).Text <> gConstOrgFormat Then
      If Not Validate_Org(mskOrg_code(1), , "หน่วยงานต้นสังกัดถึง") Then mLock.UnlockUI: If mskOrg_code(1).enabled Then mskOrg_code(1).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code(1), "หน่วยงานต้นสังกัดถึง", sOrg_name, sOrg_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg_code(1).enabled Then mskOrg_code(1).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(1).Text = sOrg_name
      pOrg_code_to = Replace$(mskOrg_code(1).Text, "-", "")
   End If
   
   If pOrg_code_to <> "" And pOrg_code_fr = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงานต้นสังกัดจาก", vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg_code(0).enabled Then mskOrg_code(0).SetFocus
      GoTo BEFORE_EXIT
'   ElseIf pOrg_code_fr <> "" And pOrg_code_to = "" Then
'      mskOrg_code(1).Text = mskOrg_code(0).Text
'      txtorg_name(1).Text = txtorg_name(0).Text
   ElseIf pOrg_code_fr <> "" And pOrg_code_to <> "" And val(pOrg_code_fr) > val(pOrg_code_to) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "หน่วยงานต้นสังกัดถึง", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg_code(0).enabled Then mskOrg_code(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If

   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

