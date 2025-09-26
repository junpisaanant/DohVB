VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS217 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7230
   ClientLeft      =   -120
   ClientTop       =   1290
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7230
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   19
      Top             =   6450
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   7
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   20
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
      Top             =   6540
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1095
      Left            =   120
      TabIndex        =   10
      Top             =   60
      Width           =   11475
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   285
         Left            =   5670
         TabIndex        =   3
         Top             =   660
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   285
         Left            =   6360
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin EMS.SmartTextBox txtorg_name 
         Height          =   315
         Left            =   6720
         TabIndex        =   23
         Top             =   660
         Width           =   2835
         _ExtentX        =   5001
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
      Begin VB.CommandButton cmdEng_id_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2415
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdEng_id_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6360
         Style           =   1  'Graphical
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   300
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9840
         TabIndex        =   4
         Top             =   300
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9840
         TabIndex        =   5
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   300
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   660
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDoh_no 
         Height          =   285
         Left            =   1725
         TabIndex        =   2
         Top             =   660
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtEng_id_From 
         Height          =   315
         Left            =   1725
         TabIndex        =   0
         Top             =   300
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
         Left            =   2775
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   300
         Width           =   2595
         _ExtentX        =   4577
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
      Begin EMS.SmartTextBox txtEng_id_To 
         Height          =   315
         Left            =   5670
         TabIndex        =   1
         Top             =   300
         Width           =   645
         _ExtentX        =   1138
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
         Left            =   6720
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   300
         Width           =   2835
         _ExtentX        =   5001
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
      Begin VB.Label lblorg 
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงานต้นสังกัด"
         Height          =   255
         Left            =   4260
         TabIndex        =   22
         Top             =   690
         Width           =   1305
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   345
         TabIndex        =   13
         Top             =   300
         Width           =   1305
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5370
         TabIndex        =   18
         Top             =   360
         Width           =   270
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   60
         TabIndex        =   12
         Top             =   660
         Width           =   1605
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   9
      Top             =   6540
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   5175
      Left            =   120
      TabIndex        =   6
      Top             =   1230
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   9128
      Version         =   "2.0"
      AutomaticSort   =   -1  'True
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
      ColumnsCount    =   7
      Column(1)       =   "frmEMSS217.frx":0000
      Column(2)       =   "frmEMSS217.frx":0148
      Column(3)       =   "frmEMSS217.frx":0278
      Column(4)       =   "frmEMSS217.frx":03C4
      Column(5)       =   "frmEMSS217.frx":051C
      Column(6)       =   "frmEMSS217.frx":0658
      Column(7)       =   "frmEMSS217.frx":0784
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS217.frx":08B8
      FormatStyle(2)  =   "frmEMSS217.frx":0998
      FormatStyle(3)  =   "frmEMSS217.frx":0AF4
      FormatStyle(4)  =   "frmEMSS217.frx":0BA4
      FormatStyle(5)  =   "frmEMSS217.frx":0C58
      FormatStyle(6)  =   "frmEMSS217.frx":0D30
      FormatStyle(7)  =   "frmEMSS217.frx":0DE8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS217.frx":0E08
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6120
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS217"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS217"
Private Const SCREEN_ID = "EMSS217"
Private Const TITLE_NAME = "สืบค้นหน่วยงานเจ้าของเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private mDOH_ID As String

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long
Private mORG_ID As String

Private Const CONST_COL_COUNT = 11
Private Const CONST_COUNT = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_TYPE_CAL = 2
Private Const CONST_OWNER_ORG_ID = 3
Private Const CONST_CON_EFF_DATE = 4
Private Const CONST_CON_EXP_DATE = 5
Private Const CONST_RENT_ORG_NAME = 6
Private Const CONST_EQ_RENT_ORG_NAME = 7
Private Const CONST_CON_END_DATE = 8
'Private Const CONST_RENT_ORG_CODE = 9
'Private Const CONST_EQ_RENT_ORG_CODE = 10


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
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = mskDoh_no.Name Then
            If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
               obj.Text = gConstMachineFormat9
            Else ' นอกเงินทุน
               obj.Text = gConstMachineFormat8
            End If
         End If
         If obj.Name = mskOrg_code.Name Then
            obj.Text = gConstOrgFormat
         End If
      End If
   Next
   mArray.Clear
   mGridEX.Rebind
   mDOH_ID = ""
   mORG_ID = ""
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   mLock.UnlockUI: If txtEng_id_From.enabled Then txtEng_id_From.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      If Trim$(frm.DOH_NO) = "" Then Unload frm: GoTo BEFORE_EXIT
      mskDoh_no.Text = frm.DOH_NO
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
   mLock.UnlockUI: If mskDoh_no.enabled Then mskDoh_no.SetFocus
   Unload frm
   Screen.MousePointer = vbDefault

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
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
   mLock.UnlockUI: If txtEng_id_From.enabled Then txtEng_id_From.SetFocus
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
   mLock.UnlockUI: If txtEng_id_To.enabled Then txtEng_id_To.SetFocus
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

Private Sub cmdOrg_id_Click()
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
      mskOrg_code.Text = Format_Org(sData)
      txtOrg_name.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg_code.enabled Then mskOrg_code.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not frm Is Nothing Then Set frm = Nothing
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
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS217

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.fileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hWnd, True)
   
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

   cmdDialog.fileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.fileName
   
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
      mskDoh_no.Mask = gConstMachineMask9
   Else ' นอกเงินทุน
      mskDoh_no.Mask = gConstMachineMask8
   End If
   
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
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS217 = Nothing
   'Set frmEMSS128 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_no_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   mDOH_ID = ""
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDoh_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDoh_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub mskDoh_no_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sORG_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mskDoh_no.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_no_KeyDown")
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

   Call Grid_Init_Default(GridDetail, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2.5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานต้นสังกัด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันสิ้นสุดการเช่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้เช่า", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานผู้เช่าในสัญญาเช่า", 5, jgexAlignLeft)
   m_TotalWidth = 24.5

   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)

   Call mArray.Init(CONST_COL_COUNT)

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
Dim RowCount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind

   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E2_SrhOwnerOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
         pData(CONST_COUNT) = i + 1
         pData(CONST_DOH_NO) = Format_Machine(pDataReturn(0))
         pData(CONST_OWNER_ORG_ID) = Format_Org(pDataReturn(1)) & " " & pDataReturn(2)
         pData(CONST_TYPE_CAL) = pDataReturn(11)
         pData(CONST_CON_EFF_DATE) = UserDateToThai(pDataReturn(3))
        ' pData(CONST_CON_END_DATE) = UserDateToThai(pDataReturn(4))
         pData(CONST_CON_EXP_DATE) = UserDateToThai(pDataReturn(5))
         If pDataReturn(6) <> "" Then
            pData(CONST_RENT_ORG_NAME) = Format_Org(pDataReturn(6)) & " " & pDataReturn(7)
         Else
            pData(CONST_RENT_ORG_NAME) = ""
         End If
         If pDataReturn(8) <> "" Then
            pData(CONST_EQ_RENT_ORG_NAME) = Format_Org(pDataReturn(8)) & " " & pDataReturn(9)
         Else
            pData(CONST_EQ_RENT_ORG_NAME) = ""
         End If
        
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
Dim sOWN_ORG_ID As String
Dim sFormat As String

   AddVarData = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If

   sDOH_ID = ""
   sEQ_TYPE_CODE_FROM = ""
   sEQ_TYPE_CODE_TO = ""
   sOWN_ORG_ID = ""

   If Trim$(mskDoh_no.Text) <> sFormat Then sDOH_ID = Trim$(mDOH_ID)
   If Trim$(txtEng_id_From.Text) <> "" Then sEQ_TYPE_CODE_FROM = Trim$(txtEng_id_From.Text)
   If Trim$(txtEng_id_To.Text) <> "" Then sEQ_TYPE_CODE_TO = Trim$(txtEng_id_To.Text)
   If Trim$(txtOrg_name.Text) <> "" Then sOWN_ORG_ID = Trim$(mORG_ID)
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Trim$(sDOH_ID) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_ID", sDOH_ID) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sEQ_TYPE_CODE_FROM) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_FROM", sEQ_TYPE_CODE_FROM) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sEQ_TYPE_CODE_TO) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE_TO", sEQ_TYPE_CODE_TO) Then GoTo BEFORE_EXIT
   End If
      '/*kam add
   If Trim$(sOWN_ORG_ID) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "OWNER_ORG_ID", sOWN_ORG_ID) Then GoTo BEFORE_EXIT
   End If
   '*/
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
Dim sORG_ID As String
Dim i As Long
Dim sFormat As String

   Validate_Data = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If

   If Trim$(txtEng_id_From.Text) = "" And Trim$(txtEng_id_To.Text) = "" And Trim$(mskDoh_no.Text) = sFormat And Trim$(mskOrg_code.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEng_id_From.enabled Then txtEng_id_From.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtEng_id_From.Text) <> "" Then
      If Not ValidateEng_id_From Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEng_id_To.Text) <> "" Then
      If Not ValidateEng_id_To Then GoTo BEFORE_EXIT
      If Trim$(txtEng_id_From.Text) = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกลจาก", vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtEng_id_From.enabled Then txtEng_id_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(txtEng_id_From.Text) > val(txtEng_id_To.Text) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสเครื่องจักรกลถึง", vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtEng_id_To.enabled Then txtEng_id_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If Trim$(mskDoh_no.Text) <> sFormat Then
      If Not GetDataintomskDoh_no Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrg_code.Text) <> gConstOrgFormat Then
      If Not Validate_Org(mskOrg_code, , lblOrg.Caption) Then mLock.UnlockUI: If mskOrg_code.enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code, lblOrg.Caption, sOrg_name, sORG_ID) Then mLock.UnlockUI: If mskOrg_code.enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name.Text = sOrg_name
      mORG_ID = sORG_ID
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
Private Function ValidateData_Doh() As Boolean
On Error GoTo ErrHandle

   ValidateData_Doh = False

   If Not Validate_MskMachine(mskDoh_no, True, Label11.Caption) Then
      mLock.UnlockUI: If mskDoh_no.enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData_Doh = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Doh")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Doh", gErrhandler.LastErrMsg
End Function
Private Function GetDataintomskDoh_no() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String
Dim sDOH_ID As String

   GetDataintomskDoh_no = False

   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
   End If

   If mskDoh_no.Text = sFormat Then
      mLock.UnlockUI: If mskDoh_no.enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData_Doh Then GoTo BEFORE_EXIT
   If Not LoadDataMskDoh_id(mskDoh_no, Label11.Caption, sDOH_ID) Then
      mLock.UnlockUI: If mskDoh_no.enabled Then mskDoh_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   mDOH_ID = Trim$(sDOH_ID)

   GetDataintomskDoh_no = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataintomskDoh_no")
   Err.Raise gErrhandler.LastErrNo, "GetDataintomskDoh_no", gErrhandler.LastErrMsg
End Function

Private Sub mskOrg_code_Change()
On Error GoTo ErrHandle
   
   txtOrg_name.Text = ""
   mORG_ID = ""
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

Private Sub mskOrg_code_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg_code)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_code_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_code_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sOrg_name As String
Dim sORG_ID As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg_code.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code, , lblOrg.Caption) Then mLock.UnlockUI: If mskOrg_code.enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code, lblOrg.Caption, sOrg_name, sORG_ID) Then mLock.UnlockUI: If mskOrg_code.enabled Then mskOrg_code.SetFocus: GoTo BEFORE_EXIT
      txtOrg_name.Text = sOrg_name
      mORG_ID = sORG_ID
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

Private Sub txtEng_id_From_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtEng_name_From.Text = ""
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
      mLock.UnlockUI: If txtEng_id_From.enabled Then txtEng_id_From.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id_From.Text, sEngName, "รหัสเครื่องจักรกลจาก") Then
      mLock.UnlockUI: If txtEng_id_From.enabled Then txtEng_id_From.SetFocus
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
   cmdPrint.enabled = False
   chkToFile.value = False
   Frame3.enabled = False
   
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
      mLock.UnlockUI: If txtEng_id_To.enabled Then txtEng_id_To.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id_To.Text, sEngName, "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI: If txtEng_id_To.enabled Then txtEng_id_To.SetFocus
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

