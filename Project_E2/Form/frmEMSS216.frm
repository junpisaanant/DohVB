VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS216 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7365
   ClientLeft      =   420
   ClientTop       =   1230
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   ScaleHeight     =   7365
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1500
      TabIndex        =   16
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5430
         TabIndex        =   18
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   17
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
      TabIndex        =   9
      Top             =   6585
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1245
      Left            =   120
      TabIndex        =   11
      Top             =   0
      Width           =   11505
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   1
         Left            =   5790
         TabIndex        =   2
         Text            =   "Combo1"
         Top             =   300
         Width           =   1695
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Index           =   0
         Left            =   3300
         TabIndex        =   1
         Text            =   "Combo1"
         Top             =   315
         Width           =   1695
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6465
         Style           =   1  'Graphical
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   705
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   345
         Left            =   10005
         TabIndex        =   5
         Top             =   225
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   345
         Left            =   10005
         TabIndex        =   6
         Top             =   675
         Width           =   1335
      End
      Begin VB.CommandButton cmdOrg_id 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2040
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   705
         Width           =   315
      End
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   0
         Left            =   2400
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   705
         Width           =   3090
         _ExtentX        =   5450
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1380
         TabIndex        =   0
         Top             =   315
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   0
         Left            =   1380
         TabIndex        =   3
         Top             =   705
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_code 
         Height          =   300
         Index           =   1
         Left            =   5790
         TabIndex        =   4
         Top             =   705
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrg_name 
         Height          =   315
         Index           =   1
         Left            =   6810
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   705
         Width           =   3090
         _ExtentX        =   5450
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
      Begin VB.Label lblMonth 
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   5535
         TabIndex        =   23
         Top             =   315
         Width           =   585
      End
      Begin VB.Label lblMonth 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00C0FFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เดือนที่เช่า"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   2475
         TabIndex        =   22
         Top             =   315
         Width           =   750
      End
      Begin VB.Label lblToOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   315
         Left            =   5520
         TabIndex        =   21
         Top             =   735
         Width           =   195
      End
      Begin VB.Label lblYear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   450
         TabIndex        =   15
         Top             =   315
         Width           =   915
      End
      Begin VB.Label lblFromOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   105
         TabIndex        =   14
         Top             =   705
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   6585
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   5190
      Left            =   120
      TabIndex        =   10
      Top             =   1320
      Width           =   11475
      _ExtentX        =   20241
      _ExtentY        =   9155
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      ColumnAutoResize=   -1  'True
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmEMSS216.frx":0000
      Column(2)       =   "frmEMSS216.frx":0170
      Column(3)       =   "frmEMSS216.frx":02A0
      Column(4)       =   "frmEMSS216.frx":03E0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS216.frx":052C
      FormatStyle(2)  =   "frmEMSS216.frx":060C
      FormatStyle(3)  =   "frmEMSS216.frx":0768
      FormatStyle(4)  =   "frmEMSS216.frx":0818
      FormatStyle(5)  =   "frmEMSS216.frx":08CC
      FormatStyle(6)  =   "frmEMSS216.frx":09A4
      FormatStyle(7)  =   "frmEMSS216.frx":0A5C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS216.frx":0A7C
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
Attribute VB_Name = "frmEMSS216"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS216"
Private Const SCREEN_ID = "EMSS216"
Private Const TITLE_NAME = "สืบค้นรายได้จากการเช่าเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long
Private BUDGET_EQUIP_TYPE As String
Private mORG_ID As String

Private mRentMonthFrom As String
Private mRentMonthTo As String

Private Const C216_ORG_FROM As Long = 0
Private Const C216_ORG_TO As Long = 1

Private Const C216_YEAR As Long = 0
Private Const C216_YEAR_FROM As Long = 1
Private Const C216_YEAR_TO As Long = 2

Private Const C216_MONTH_FROM As Long = 0
Private Const C216_MONTH_TO As Long = 1

Private Const CONST_COL_COUNT = 4
Private Const CONST_COUNT = 0
Private Const CONST_YEAR = 1
Private Const CONST_MONTH = 2
Private Const CONST_TOT_AMOUNT = 3



Private Sub cboMonth_LostFocus(Index As Integer)
On Error GoTo ErrHandle
   Dim pRentMonth As String
   
   pRentMonth = ""
   
   pRentMonth = cboMonth(Index).listindex
   If pRentMonth >= 0 Then
      If Len(pRentMonth) = 1 Then
         If pRentMonth = "9" Then
            pRentMonth = CStr(val(pRentMonth) + 1)
         Else
            pRentMonth = "0" & CStr(val(pRentMonth) + 1)
         End If
      Else
         pRentMonth = CStr(val(pRentMonth) + 1)
      End If
      
   Else
      pRentMonth = ""
   End If
   
   If Index = 0 Then
      mRentMonthFrom = pRentMonth
   Else
      mRentMonthTo = pRentMonth
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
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
         If obj.Name = mskOrg_code(C216_ORG_FROM).Name Then
            obj.Text = gConstOrgFormat
         ElseIf obj.Name = mskOrg_code(C216_ORG_TO).Name Then
            obj.Text = gConstOrgFormat
         Else
            obj.Text = gConstMskDate
         End If
      End If
   Next
   cboMonth(C216_MONTH_FROM).Text = ""
   cboMonth(C216_MONTH_TO).Text = ""
   mArray.Clear
   mGridEX.Rebind
'   mORG_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If txtYear.Enabled Then txtYear.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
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
Private Sub cmdOrg_id_Click(Index As Integer)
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
      mskOrg_code(Index).Text = Format_Org(sData)
      txtOrg_name(Index).Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus
   Unload frm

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
   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mArray, tmpArray)

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS216

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = tmpArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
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
   'If Not LoadData Then mArray.Clear: mGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   Call LoadData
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

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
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
      chkToFile.value = Unchecked
      txtToFile.Locked = True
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
Dim cbo As ComboBox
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
   For Each cbo In Me.cboMonth
      Call LoadComboBudgetMonth(cbo)
   Next cbo
   mskOrg_code(C216_ORG_FROM).Mask = gConstOrg
   mskOrg_code(C216_ORG_TO).Mask = gConstOrg
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   txtYear.Text = gUser.Default_Budget_Year
   mskOrg_code(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg_name(0).Text = gUser.Org_Name
   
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
   'Set frmEMSS229 = Nothing
   Set frmEMSS216 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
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



Private Sub mskOrg_code_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg_name(Index).Text = ""
'   mORG_ID = ""
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim sOrg_name As String
   Dim sOrg_ID As String
   Dim lblDesc As String

   If Index = 0 Then
      lblDesc = lblFromOrg.Caption
   Else
      lblDesc = lblToOrg.Caption
   End If
   
   If mskOrg_code(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not Validate_Org(mskOrg_code(Index), , lblDesc) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrg_code(Index), lblDesc, sOrg_name, sOrg_ID) Then mLock.UnlockUI: If mskOrg_code(Index).Enabled Then mskOrg_code(Index).SetFocus: GoTo BEFORE_EXIT
      txtOrg_name(Index).Text = sOrg_name
'      mORG_ID = sOrg_ID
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
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่า", 6, jgexAlignRight)

   m_TotalWidth = 16
      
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
Dim RowCount As Long
Dim sData As String
Dim pData() As String, pDataReturn() As String
Dim i As Long, lngRowCount As Long, lngColCount As Long
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
Dim cls As New clsPipeData
Dim pMonthCode As String

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSASc, "E2_SrhSumRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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


   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT - 1, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_YEAR - 1, "CAL_RENT_YEAR")
   Call cls.SetValue(CONST_MONTH - 1, "CAL_RENT_MONTH")
   Call cls.SetValue(CONST_TOT_AMOUNT - 1, "TOT_AMOUT")

   For i = 0 To lngRowCount - 1
      pData(CONST_COUNT) = i + 1
      pData(CONST_YEAR) = cls.GetValue(CONST_YEAR - 1)
      pMonthCode = cls.GetValue(CONST_MONTH - 1)
      pData(CONST_MONTH) = LongMonthTH(val(pMonthCode))
      pData(CONST_TOT_AMOUNT) = Format_Number(cls.GetValue(CONST_TOT_AMOUNT - 1), , True)
      mArray.Add pData
   Next i

   mGridEX.Rebind
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & RowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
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
   Dim pBudgetYear As String
   Dim pBudgetEquipType As String
   Dim pYearMonthFrom As String
   Dim pYearMonthTo As String
   Dim pRentOrgCodeFrom As String
   Dim pRentOrgCodeTo As String
   
   Dim pTmp1 As String
   Dim pTmp2 As String

   AddVarData = False
   
   pBudgetEquipType = ""
   pBudgetYear = ""
   pYearMonthFrom = ""
   pYearMonthTo = ""
   pRentOrgCodeFrom = ""
   pRentOrgCodeTo = ""
   
   pBudgetEquipType = gCurrBudgetEquipType
   pBudgetYear = Trim$(txtYear.Text)
   Call GetIndexOfCboBudgetMonth(cboMonth(0), pYearMonthFrom)
   Call GetIndexOfCboBudgetMonth(cboMonth(1), pYearMonthTo)
   
   If val(pYearMonthFrom) > 9 Then
      pYearMonthFrom = val(pBudgetYear) - 1 & pYearMonthFrom
   ElseIf pYearMonthFrom <> "" Then
      pYearMonthFrom = pBudgetYear & pYearMonthFrom
   End If
   If val(pYearMonthTo) > 9 Then
      pYearMonthTo = val(pBudgetYear) - 1 & pYearMonthTo
   ElseIf pYearMonthTo <> "" Then
      pYearMonthTo = pBudgetYear & pYearMonthTo
   End If
   
   If Trim$(mskOrg_code(0).Text) <> gConstOrgFormat Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(Trim$(mskOrg_code(0).Text), 1, 3)
      pTmp2 = Mid$(Trim$(mskOrg_code(0).Text), 5, 2)
      pRentOrgCodeFrom = pTmp1 & pTmp2
   End If
   
   If Trim$(mskOrg_code(1).Text) <> gConstOrgFormat Then
      pTmp1 = ""
      pTmp2 = ""
      pTmp1 = Mid$(Trim$(mskOrg_code(1).Text), 1, 3)
      pTmp2 = Mid$(Trim$(mskOrg_code(1).Text), 5, 2)
      pRentOrgCodeTo = pTmp1 & pTmp2
   End If
   
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", pBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE_FR", pRentOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_CODE_TO", pRentOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_FR", pYearMonthFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "YEAR_MONTH_TO", pYearMonthTo) Then GoTo BEFORE_EXIT
   
   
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
   Dim ORG_FR As String
   Dim ORG_TO As String
   Dim sOrgCode As String, sOrgSubCode As String
   Dim isFromSetFocus As Boolean

   Validate_Data = False

   If Trim$(mskOrg_code(1).Text) = gConstOrgFormat Then
      mskOrg_code(1).Text = Trim$(mskOrg_code(0).Text)
   End If
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtYear.Text) < 4 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblYear.Caption, "จำนวนปีงบประมาณต้องมี 4 หลัก"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If GetListIndexByText(cboMonth(0)) > GetListIndexByText(cboMonth(1)) Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblMonth(0) & "(" & lblMonth(1).Caption & ")", "ข้อมูลเดือนที่เลือกต้องไม่น้อยกว่าเดือนที่เช่า"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboMonth(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mRentMonthFrom = "" And mRentMonthTo <> "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMonth(0).Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboMonth(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrg_code(0), mskOrg_code(1), txtOrg_name(0), txtOrg_name(1), False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrg_code(0).Enabled Then mskOrg_code(0).SetFocus
      Else
         If mskOrg_code(1).Enabled Then mskOrg_code(1).SetFocus
      End If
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

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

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

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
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
Private Sub AddTaxDate(iCombo As Integer)
Dim i As Integer
On Error Resume Next

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With cboMonth(iCombo)
      .Clear
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

   End With
End Sub
