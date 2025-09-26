VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS222 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7245
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   11640
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7245
   ScaleWidth      =   11640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   18
      Top             =   6480
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   7
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   10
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
      Left            =   10260
      TabIndex        =   8
      Top             =   6570
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1230
      Left            =   120
      TabIndex        =   15
      Top             =   30
      Width           =   11475
      Begin VB.CommandButton cmdEng_id_to 
         Caption         =   "..."
         Height          =   300
         Left            =   6240
         Style           =   1  'Graphical
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   315
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   7395
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   720
         Width           =   375
      End
      Begin VB.CommandButton cmdEng_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2025
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   315
         Width           =   315
      End
      Begin VB.CommandButton cmd_PR_TYPE_CODE 
         Caption         =   "..."
         Height          =   300
         Left            =   2025
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   705
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10050
         TabIndex        =   4
         Top             =   315
         Width           =   1290
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10050
         TabIndex        =   5
         Top             =   675
         Width           =   1290
      End
      Begin EMS.SmartTextBox txtEng_id 
         Height          =   315
         Left            =   1365
         TabIndex        =   0
         Top             =   315
         Width           =   615
         _ExtentX        =   1085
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
      Begin EMS.SmartTextBox txtEng_name 
         Height          =   315
         Left            =   2385
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   315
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
      Begin EMS.SmartTextBox txtPR_type_code 
         Height          =   315
         Left            =   1365
         TabIndex        =   2
         Top             =   705
         Width           =   615
         _ExtentX        =   1085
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
      Begin EMS.SmartTextBox txtPR_type_name 
         Height          =   315
         Left            =   2385
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   705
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   6255
         TabIndex        =   3
         Top             =   720
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEng_id_to 
         Height          =   315
         Left            =   5565
         TabIndex        =   1
         Top             =   315
         Width           =   615
         _ExtentX        =   1085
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
      Begin EMS.SmartTextBox txtEng_name_to 
         Height          =   315
         Left            =   6615
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   315
         Width           =   2625
         _ExtentX        =   4630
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5070
         TabIndex        =   24
         Top             =   315
         Width           =   375
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ต้องการใช้"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5175
         TabIndex        =   21
         Top             =   735
         Width           =   1050
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   75
         TabIndex        =   17
         Top             =   315
         Width           =   1260
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มประเภท"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   435
         TabIndex        =   16
         Top             =   705
         Width           =   855
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   6570
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   5160
      Left            =   120
      TabIndex        =   9
      Top             =   1305
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   9102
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
      Column(1)       =   "frmEMSS222.frx":0000
      Column(2)       =   "frmEMSS222.frx":0148
      Column(3)       =   "frmEMSS222.frx":0278
      Column(4)       =   "frmEMSS222.frx":03A8
      Column(5)       =   "frmEMSS222.frx":04EC
      Column(6)       =   "frmEMSS222.frx":061C
      Column(7)       =   "frmEMSS222.frx":0748
      Column(8)       =   "frmEMSS222.frx":087C
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS222.frx":09A4
      FormatStyle(2)  =   "frmEMSS222.frx":0B00
      FormatStyle(3)  =   "frmEMSS222.frx":0BB0
      FormatStyle(4)  =   "frmEMSS222.frx":0C64
      FormatStyle(5)  =   "frmEMSS222.frx":0D3C
      FormatStyle(6)  =   "frmEMSS222.frx":0DF4
      FormatStyle(7)  =   "frmEMSS222.frx":0ED4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS222.frx":0EF4
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7590
      Top             =   6570
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS222"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS222"
Private Const SCREEN_ID = "EMSS222"
Private Const TITLE_NAME = "สืบค้นอัตราค่าเช่าเครื่องจักรกลเอกชน"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mORG_ID_FROM As String
Private mORG_ID_TO As String

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const CONST_COL_COUNT = 11
Private Const CONST_EFF_DATE = 0
Private Const CONST_EQ_TYPE_CODE = 1
Private Const CONST_PR_EQ_TYPE_CODE = 2
Private Const CONST_PR_EQ_IND_CODE = 3
Private Const CONST_RATE_RENT_H = 4
Private Const CONST_RATE_RENT_D = 5
Private Const CONST_RATE_RENT_M = 6
Private Const CONST_RATE_RENT_A = 7
Private Const CONST_EQ_TYPE_NAME = 8
Private Const CONST_PR_EQ_TYPE_NAME = 9
Private Const CONST_PR_EQ_IND_NAME = 10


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

Private Sub cmd_PR_TYPE_CODE_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS230
Dim sData As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateEng_id Then GoTo BEFORE_EXIT
   Set frm = New frmEMSS230
   frm.eqTypeCode = Trim$(txtEng_id.Text)
   Load frm
   mLock.UnlockUI
   If frm.DataNotFound Then
      Unload frm
      Set frm = Nothing
      GoTo BEFORE_EXIT
   End If
   frm.Show vbModal
   If Not frm.Cancel Then
      txtPR_type_code.Text = frm.Code
      txtPR_type_name.Text = frm.Desc
      Unload frm
      Set frm = Nothing
   End If
   mLock.UnlockUI: If txtPR_type_code.Enabled Then txtPR_type_code.SetFocus
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd_PR_TYPE_CODE_Click")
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
      If TypeOf obj Is ComboBox Then
         obj.Text = ""
         obj.listindex = -1
      End If
   Next
   mskDate(0).Text = gConstMskDate
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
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
         txtEng_id.Text = frm.gId
         txtEng_name.Text = frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
   Unload frm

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

Private Sub cmdEng_id_To_Click()
On Error GoTo ErrHandle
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
         txtEng_id_to.Text = frm.gId
         txtEng_name_to.Text = frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id_to.Enabled Then txtEng_id_to.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_to_Click")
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim ErrCode As Long
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mArray, tmpArray)


   Load frmPreview
      
   Set mClsReport = New clsRptEMSS222

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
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
   Set tmpArray = Nothing
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Set tmpArray = Nothing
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
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid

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
   'Set frmEMSS129 = Nothing
   'Set frmEMSS230 = Nothing
   Set frmEMSS222 = Nothing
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
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not LoadData_Engid(txtEng_id.Text, sEngName, Label1.Caption) Then
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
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

Private Function ValidateEng_id_To() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEng_id_To = False

   If Not Validate_Engid(txtEng_id_to.Text, Label3.Caption) Then
      mLock.UnlockUI: If txtEng_id_to.Enabled Then txtEng_id_to.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not LoadData_Engid(txtEng_id_to.Text, sEngName, Label3.Caption) Then
      mLock.UnlockUI: If txtEng_id_to.Enabled Then txtEng_id_to.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtEng_name_to.Text = sEngName
   
   ValidateEng_id_To = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id_to")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id_to", gErrhandler.LastErrMsg
End Function
Private Function ValidatePrivate_Type() As Boolean
On Error GoTo ErrHandle
Dim sPR_EQ_TYPE_NAME As String

   ValidatePrivate_Type = False

   If Not Validate_PR_EQUIP_TYPE(txtPR_type_code.Text, Label2.Caption) Then
      mLock.UnlockUI: If txtPR_type_code.Enabled Then txtPR_type_code.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_E2_GetPrEqType(txtEng_id.Text, txtPR_type_code.Text, Label2.Caption, sPR_EQ_TYPE_NAME) Then
      mLock.UnlockUI: If txtPR_type_code.Enabled Then txtPR_type_code.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtPR_type_name.Text = sPR_EQ_TYPE_NAME

   ValidatePrivate_Type = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function LoadData_E2_GetPrEqType(ByRef ENG_ID As String, ByRef PR_EQ_TYPE_CODE As String, ByRef sDatail As String, ByRef PR_EQ_TYPE_NAME As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sEng_id As String
Dim sPR_EQ_TYPE_CODE As String
Dim sStatus As String
Dim sOk As String

   LoadData_E2_GetPrEqType = False

   PR_EQ_TYPE_NAME = ""
   
   sEng_id = Trim$(ENG_ID)
   sPR_EQ_TYPE_CODE = Trim$(PR_EQ_TYPE_CODE)

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", sPR_EQ_TYPE_CODE) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetPrEqType", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_GetPrEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , sDatail) Then GoTo BEFORE_EXIT

   'Output Data
   PR_EQ_TYPE_NAME = gSASc.SASDGetValue(rcode, "PR_EQ_TYPE_NAME")     'รายละเอียด
   
   LoadData_E2_GetPrEqType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_E2_GetPrEqType")
   Err.Raise gErrhandler.LastErrNo, "LoadData_E2_GetPrEqType", gErrhandler.LastErrMsg
End Function

Private Sub txtEng_id_Change()
On Error GoTo ErrHandle

   txtEng_name.Text = ""
   txtPR_type_code.Text = ""
   txtPR_type_name.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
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
Private Sub txtEng_id_To_Change()
On Error GoTo ErrHandle

   txtEng_name_to.Text = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_to_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtEng_id_To_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id_to)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_to_GotFocus")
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
      If Trim$(txtEng_id_to.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id_To Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_to_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPR_type_code_Change()
On Error GoTo ErrHandle

   txtPR_type_name.Text = ""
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
Private Sub txtPR_type_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Trim$(txtPR_type_code.Text) = "" Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not ValidateEng_id Then txtEng_name.Text = "":   GoTo BEFORE_EXIT
      If Not ValidatePrivate_Type Then txtPR_type_name.Text = "": GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPR_type_code_KeyDown")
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
   
   'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มใช้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มประเภท", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มสภาพ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อชั่วโมง", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อวัน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อเดือน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาต่อปี", 2, jgexAlignRight)
   
   
   m_TotalWidth = 22
      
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
'Dim Rowcount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
'   rcode = gSASc.CallService("E2_SrhPrivateRate", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_SrhPrivateRate" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_SrhPrivateRate", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
      If pDataReturn(10) <> "" Then
         pData(CONST_EFF_DATE) = ThaiDate(pDataReturn(10))
      Else
         pData(CONST_EFF_DATE) = ""
      End If
      pData(CONST_EQ_TYPE_CODE) = pDataReturn(0)
      
'      pData(CONST_PR_EQ_TYPE_NAME) = pDataReturn(3)
'      pData(CONST_PR_EQ_IND_NAME) = pDataReturn(5)
      pData(CONST_RATE_RENT_H) = Format_Number(pDataReturn(6))
      pData(CONST_RATE_RENT_D) = Format_Number(pDataReturn(7))
      pData(CONST_RATE_RENT_M) = Format_Number(pDataReturn(8))
      pData(CONST_RATE_RENT_A) = Format_Number(pDataReturn(9))
      
      pData(CONST_EQ_TYPE_NAME) = pDataReturn(1)
      pData(CONST_PR_EQ_TYPE_CODE) = pDataReturn(2) & " " & pDataReturn(3)
      pData(CONST_PR_EQ_IND_CODE) = pDataReturn(4) & " " & pDataReturn(5)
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
Dim sPR_EQ_TYPE_CODE_CODE As String: Dim sEQ_TYPE_CODE_FR As String: Dim sEQ_TYPE_CODE_TO As String
Dim sOrg_Code_From As String: Dim sOrg_Code_To As String
Dim sDate As String

   AddVarData = False
   sEQ_TYPE_CODE_FR = ""
   sEQ_TYPE_CODE_TO = ""
   sPR_EQ_TYPE_CODE_CODE = ""
   sEQ_TYPE_CODE_FR = Trim$(txtEng_id.Text)
   sEQ_TYPE_CODE_TO = Trim$(txtEng_id_to.Text)
   sDate = mskDate(0).Text
   
   If Trim$(txtPR_type_code.Text) <> "" Then sPR_EQ_TYPE_CODE_CODE = Trim$(txtPR_type_code.Text)
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If Trim$(sEQ_TYPE_CODE_FR) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FR", sEQ_TYPE_CODE_FR) Then GoTo BEFORE_EXIT
      If Trim$(sEQ_TYPE_CODE_TO) = "" Then
         If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", sEQ_TYPE_CODE_FR) Then GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(sEQ_TYPE_CODE_TO) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", sEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
   If Trim$(sPR_EQ_TYPE_CODE_CODE) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "PR_EQ_TYPE_CODE", sPR_EQ_TYPE_CODE_CODE) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sDate) <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "EFF_DATE", DateDMY2YMD(sDate)) Then GoTo BEFORE_EXIT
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

Dim sOrg_Code_From As String: Dim sOrg_Code_To As String
Dim i As Long

   Validate_Data = False

   If Trim$(txtEng_id.Text) = "" And Trim$(txtEng_id_to.Text) = "" And Trim$(txtPR_type_code.Text) = "" And mskDate(0).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEng_id.Text) <> "" Then
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEng_id_to.Text) <> "" Then
      'If Not ValidateEng_id Then GoTo BEFORE_EXIT
      If Not ValidateEng_id_To Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPR_type_code.Text) <> "" Then
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
      If Not ValidatePrivate_Type Then GoTo BEFORE_EXIT
   End If
' **********NEW VALIDATE BY TAWEEWAT 12/10/2004*********
   sOrg_Code_From = Replace$(txtEng_id.Text, "-", "")
   sOrg_Code_To = Replace$(txtEng_id_to.Text, "-", "")
   
   If sOrg_Code_To <> "" And sOrg_Code_From = "" Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกลจาก", vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   ElseIf sOrg_Code_From <> "" And sOrg_Code_To <> "" And val(sOrg_Code_From) > val(sOrg_Code_To) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกลถึง", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEng_id.Enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
' **********END VALIDATE BY TAWEEWAT 12/10/2004*********
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function
