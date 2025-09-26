VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS140 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   ScaleHeight     =   7230
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1440
      TabIndex        =   20
      Top             =   6510
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   13
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   21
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1485
      Left            =   90
      TabIndex        =   15
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3180
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   330
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5340
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   330
         Width           =   375
      End
      Begin VB.CommandButton cmdOrgid_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7005
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   750
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg_from 
         Caption         =   "..."
         Height          =   300
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   720
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9960
         TabIndex        =   9
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9960
         TabIndex        =   8
         Top             =   300
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3330
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   735
         Width           =   2415
         _ExtentX        =   4260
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   300
         Left            =   2025
         TabIndex        =   4
         Top             =   735
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7410
         TabIndex        =   19
         TabStop         =   0   'False
         Top             =   750
         Width           =   2415
         _ExtentX        =   4260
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
      Begin MSMask.MaskEdBox MskOrgid_To 
         Height          =   300
         Left            =   6105
         TabIndex        =   6
         Top             =   750
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2010
         TabIndex        =   0
         Top             =   330
         Width           =   1155
         _ExtentX        =   2037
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
         Left            =   4140
         TabIndex        =   2
         Top             =   330
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStartDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่ พ.1-26"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1125
         TabIndex        =   23
         Top             =   360
         Width           =   825
      End
      Begin VB.Label lblEndDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3885
         TabIndex        =   22
         Top             =   360
         Width           =   180
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   120
         TabIndex        =   18
         Top             =   735
         Width           =   1860
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   5790
         TabIndex        =   16
         Top             =   780
         Width           =   225
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10230
      TabIndex        =   14
      Top             =   6585
      Width           =   1335
   End
   Begin GridEX20.GridEX GridDetail 
      Height          =   4875
      Left            =   90
      TabIndex        =   10
      Top             =   1620
      Width           =   11520
      _ExtentX        =   20320
      _ExtentY        =   8599
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      UseEvenOddColor =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS140.frx":0000
      Column(2)       =   "frmEMSS140.frx":0188
      Column(3)       =   "frmEMSS140.frx":02C4
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS140.frx":041C
      FormatStyle(2)  =   "frmEMSS140.frx":04FC
      FormatStyle(3)  =   "frmEMSS140.frx":0658
      FormatStyle(4)  =   "frmEMSS140.frx":0708
      FormatStyle(5)  =   "frmEMSS140.frx":07BC
      FormatStyle(6)  =   "frmEMSS140.frx":0894
      FormatStyle(7)  =   "frmEMSS140.frx":094C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS140.frx":096C
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7545
      Top             =   6585
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS140"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS140"
Private Const SCREEN_ID = "EMSS140"
Private Const TITLE_NAME = "สืบค้นเครื่องจักรกลที่บันทึก พ.1-26 เพื่อจำหน่ายแต่ยังไม่ยืนยันการรับรอง"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"

Private BUDGET_EQUIP_TYPE As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String

Private Const CONST_COL_COUNT = 5

Private Const CONST_ORDER_NO = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_P126_DOC_DATE = 2
Private Const CONST_P126_DOC_NO = 3
Private Const CONST_DOH_NO = 4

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
   
   If mskOrgid_from.enabled Then
      mLock.UnlockUI
      mskOrgid_from.SetFocus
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

Private Sub cmdORG_From_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_From_Click")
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

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)
   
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
      cmdPrint.enabled = True 'just for print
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

Private Sub Form_Activate()
On Error GoTo ErrHandle


   frmMain.cStatusBar1.FormNo = SCREEN_ID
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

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
   Next
   
   mskOrgid_from.Text = gConstOrgFormat
   mskOrgid_To.Text = gConstOrgFormat
   
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   mLock.UnlockUI
   mskOrgid_from.SetFocus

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
   
   Dim i As Integer
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next
   Call InitForm_Style(Me)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType 'gSelectBudget
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.Org_Name
'   txtYear.Text = gUser.Default_Budget_Year
   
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-26", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-26", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignLeft)
   
   m_TotalWidth = 8
   
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridDetail, mArray, , True)
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   GridDetail.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim isFromSetFocus As Boolean
Dim obj As control
   ValidateData = False
   
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)

   If ORG_ID_FROM = gConstOrgFormat And ORG_ID_TO = gConstOrgFormat And _
      mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   '******************ORG_ID***************'
   
   If Not Validate_Date(mskDate(0).Text, True, , "วันที่ พ.1-26", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Validate_Date(mskDate(1).Text, True, , "วันที่ พ.1-26 (ถึง) ", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ พ.1-26", "ถึง", False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         mskDate(0).SetFocus
      Else
         mskDate(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_OrgCode_FromTo(mskOrgid_from, mskOrgid_To, txtOrgName_From, txtOrgName_To, False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrgid_from.enabled Then mskOrgid_from.SetFocus
      Else
         If mskOrgid_To.enabled Then mskOrgid_To.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , lblStartDate.Caption, , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , lblStartDate.Caption, , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่ พ.1-26 จาก", "ถึง", False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sChek As String
Dim pData() As String
Dim lRows As Long, lCols As Long
Dim sOrg_From As String
Dim sOrg_To As String
Dim sFromP126Date As String
Dim sToP126Date As String
Dim s As String
Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   
   LoadData = False

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      sOrg_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   Else
      sOrg_From = ""
   End If
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      sOrg_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   Else
      sOrg_To = ""
   End If
   
   If Trim$(mskDate(0).Text) <> gConstMskDate Then
      sFromP126Date = DateDMY2YMD(mskDate(0).Text)
   End If
   
   If Trim$(mskDate(1).Text) <> gConstMskDate Then
      sToP126Date = DateDMY2YMD(mskDate(1).Text)
   End If
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Len(sOrg_From) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE", sOrg_From) Then GoTo BEFORE_EXIT
   End If
   
   If Len(sOrg_To) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_SCODE_TO", sOrg_To) Then GoTo BEFORE_EXIT
   End If

   If Trim$(BUDGET_EQUIP_TYPE) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sFromP126Date) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_P126_DATE", sFromP126Date) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(sToP126Date) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_P126_DATE", sToP126Date) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", "S") Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_SrhEQDisposalNoConfirm", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   mArray.Clear
      
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   Rowcount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For lRows = 0 To Rowcount - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      
      pData(CONST_ORDER_NO) = lRows + 1
      
      'ORG_ID
      s = GetParam(sData, lCols, bEOF)
      
      'ORG_CODE_SCODE
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      'BUDGET_YEAR
      s = GetParam(sData, lCols, bEOF)
      
      'P126_DOC_DATE
      pData(CONST_P126_DOC_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      'P126_DOC_NO
      pData(CONST_P126_DOC_NO) = GetParam(sData, lCols, bEOF)
     
      'DOH_NO
      pData(CONST_DOH_NO) = Format_Machine(GetParam(sData, lCols, bEOF))
      
      mArray.Add pData
      If bEOF Then Exit For
   Next lRows
      
   mGridEX.Rebind

   LoadData = True

BEFORE_EXIT:
   Call gSaSc.SASDFree(pSASD)
   Exit Function
ErrHandle:
   Call gSaSc.SASDFree(pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS140 = Nothing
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
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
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
      If mskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_from, , "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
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
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_To, , "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim ErrCode As Long

'#############  Load Form Preview ################
   Load frmPreview
      
   Dim rpt As clsRptEMSS140
   Set rpt = New clsRptEMSS140
   rpt.m_mskOrgid_from = Me.mskOrgid_from.Text
   rpt.m_txtOrgName_From = Me.txtOrgName_From.Text
   rpt.m_MskOrgid_To = Me.mskOrgid_To.Text
   rpt.m_txtOrgName_To = Me.txtOrgName_To.Text
   Set mClsReport = rpt
   
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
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

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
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

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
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

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
   mArray.Clear
   mGridEX.Rebind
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
