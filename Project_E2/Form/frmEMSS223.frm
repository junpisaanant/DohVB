VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS223 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7110
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   12750
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7110
   ScaleWidth      =   12750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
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
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1140
      Left            =   75
      TabIndex        =   13
      Top             =   120
      Width           =   11550
      Begin VB.CommandButton cmdEng_id_To 
         Caption         =   "..."
         Height          =   300
         Left            =   6750
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdEng_id_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2115
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10155
         TabIndex        =   4
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10155
         TabIndex        =   5
         Top             =   615
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtEng_id_From 
         Height          =   315
         Left            =   1395
         TabIndex        =   0
         Top             =   270
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
         Left            =   2475
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   270
         Width           =   3135
         _ExtentX        =   5530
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
         Left            =   1395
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
      Begin EMS.SmartTextBox txtPR_type_name 
         Height          =   315
         Left            =   6030
         TabIndex        =   3
         Top             =   630
         Width           =   4080
         _ExtentX        =   7197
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
      Begin EMS.SmartTextBox txtEng_id_To 
         Height          =   315
         Left            =   6030
         TabIndex        =   1
         Top             =   270
         Width           =   675
         _ExtentX        =   1191
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
         Left            =   7110
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   270
         Width           =   3000
         _ExtentX        =   5292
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
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อกลุ่มประเภท"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   4635
         TabIndex        =   18
         Top             =   660
         Width           =   1305
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5670
         TabIndex        =   16
         Top             =   315
         Width           =   270
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   150
         TabIndex        =   15
         Top             =   270
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มประเภท"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   195
         TabIndex        =   14
         Top             =   660
         Width           =   1170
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10155
      TabIndex        =   8
      Top             =   6570
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   5130
      Left            =   75
      TabIndex        =   12
      Top             =   1305
      Width           =   11550
      _ExtentX        =   20373
      _ExtentY        =   9049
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
      ColumnsCount    =   1
      Column(1)       =   "frmEMSS223.frx":0000
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS223.frx":00C8
      FormatStyle(2)  =   "frmEMSS223.frx":0224
      FormatStyle(3)  =   "frmEMSS223.frx":02D4
      FormatStyle(4)  =   "frmEMSS223.frx":0388
      FormatStyle(5)  =   "frmEMSS223.frx":0460
      FormatStyle(6)  =   "frmEMSS223.frx":0518
      FormatStyle(7)  =   "frmEMSS223.frx":05F8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS223.frx":0618
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7590
      Top             =   6510
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS223"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS223"
Private Const SCREEN_ID = "EMSS223"
Private Const TITLE_NAME = "สืบค้นอัตราค่าเช่าเครื่องจักรกลเอกชนครั้งหลังสุด"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const CONST_COL_COUNT = 13
Private Const CONST_COUNT = 0
Private Const CONST_EQ_TYPE_CODE = 1 'รหัสเครื่องจักร
Private Const CONST_PR_EQ_TYPE_CODE = 2 'รหัสกลุ่มประเภทเครื่องจักรเอกชน
Private Const CONST_EQ_TYPE_NAME = 3 'ชื่อเครื่องจักร
Private Const CONST_PR_EQ_TYPE_NAME = 4 'ชื่อกลุ่มประเภทเครื่องจักรเอกชน
Private Const CONST_BEGIN_DATE = 5 'วันที่เริ่มเช่า
Private Const CONST_RATE_RENT = 6 'อัตราค่าเช่า
Private Const CONST_COMPANY_NAME = 7 'เช่าจากบริษัท
Private Const CONST_DOC_NO = 8 'เลขที่เอกสาร
Private Const CONST_PR_EQ_IND_CODE = 9 'รหัสสภาพเครื่องจักร
Private Const CONST_PR_EQ_IND_NAME = 10 'ชื่อรหัสสภาพเครื่องจักร
Private Const CONST_PR_RENT_TYPE_CODE = 11 'รหัสประเภทค่าเช่าเครื่องจักรเอกชน
Private Const CONST_PR_RENT_TYPE_NAME = 12 'ชื่อประเภทค่าเช่าเครื่องจักรเอกชน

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
   Next
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub cmdEng_id_From_Click()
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
         txtEng_id_From.Text = Frm.gId
         txtEng_name_From.Text = Frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus
   Unload Frm
   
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

Private Sub cmdEng_id_to_Click()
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
         txtEng_id_To.Text = Frm.gId
         txtEng_name_To.Text = Frm.gDesc
      End If
   End If
   mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
   Unload Frm
   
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS223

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
   Set frmEMSS223 = Nothing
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อเครื่องจักรกล", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มประเภท", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มเช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตราค่าเช่า", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เช่าจากบริษัท", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 5, jgexAlignLeft)
   m_TotalWidth = 35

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

'   rcode = gSASc.CallService("E2_SrhPrivateRateEnd", pSASD, CALL_SERVICE_TIMEOUT)
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_SrhPrivateRateEnd" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If

   If Not CallService(gSASc, "E2_SrhPrivateRateEnd", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
      pData(CONST_EQ_TYPE_CODE) = pDataReturn(1)
      pData(CONST_EQ_TYPE_NAME) = pDataReturn(2)
      pData(CONST_PR_EQ_TYPE_CODE) = pDataReturn(3)
      pData(CONST_PR_EQ_TYPE_NAME) = pDataReturn(4)
      pData(CONST_PR_EQ_IND_CODE) = pDataReturn(5)
      pData(CONST_PR_EQ_IND_NAME) = pDataReturn(6)
      pData(CONST_PR_RENT_TYPE_CODE) = pDataReturn(7)
      pData(CONST_PR_RENT_TYPE_NAME) = pDataReturn(8)
      pData(CONST_BEGIN_DATE) = UserDateToThai(pDataReturn(9))
      pData(CONST_RATE_RENT) = Format_Number(pDataReturn(10), 2)
      pData(CONST_COMPANY_NAME) = pDataReturn(11)
      pData(CONST_DOC_NO) = pDataReturn(12)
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


Dim sFormat As String

   AddVarData = False

   sEQ_TYPE_CODE_FROM = ""
   sEQ_TYPE_CODE_TO = ""
   sPR_EQ_TYPE_CODE = ""
   sPR_EQ_TYPE_NAME = ""
   sPR_EQ_TYPE_NAME_LIKE = ""

   If Trim$(txtEng_id_From.Text) <> "" Then sEQ_TYPE_CODE_FROM = Trim$(txtEng_id_From.Text)
   If Trim$(txtEng_id_To.Text) <> "" Then sEQ_TYPE_CODE_TO = Trim$(txtEng_id_To.Text)

   If Trim$(txtPR_type_code.Text) <> "" Then sPR_EQ_TYPE_CODE = Trim$(txtPR_type_code.Text)
   
   If Trim$(txtPR_type_name.Text) <> "" Then
      sPR_EQ_TYPE_NAME = ReplaceStarWithPercent(Trim$(txtPR_type_name.Text), sPR_EQ_TYPE_NAME_LIKE)
   End If
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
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

   Validate_Data = False


   If Trim$(txtEng_id_From.Text) = "" And Trim$(txtEng_id_To.Text) = "" _
      And Trim$(txtPR_type_code.Text) = "" And Trim$(txtPR_type_name.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtEng_id_From.Enabled Then txtEng_id_From.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtEng_id_From.Text) <> "" Then
      If Not ValidateEng_id_From Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEng_id_To.Text) <> "" Then
      If Not ValidateEng_id_to Then GoTo BEFORE_EXIT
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

   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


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
Private Sub txtEng_id_to_Change()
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
Private Sub txtEng_id_to_GotFocus()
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

Private Sub txtEng_id_to_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If Trim$(txtEng_id_To.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id_to Then GoTo BEFORE_EXIT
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
Private Function ValidateEng_id_to() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEng_id_to = False

   If Not Validate_Engid(txtEng_id_To.Text, "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadData_Engid(txtEng_id_To.Text, sEngName, "รหัสเครื่องจักรกลถึง") Then
      mLock.UnlockUI: If txtEng_id_To.Enabled Then txtEng_id_To.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   txtEng_name_To.Text = sEngName
   
   ValidateEng_id_to = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id_To")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id_To", gErrhandler.LastErrMsg
End Function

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
