VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS268 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7515
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12135
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   12135
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1395
      TabIndex        =   19
      Top             =   6525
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
         Enabled         =   0   'False
         Height          =   375
         Left            =   5430
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1230
         TabIndex        =   12
         TabStop         =   0   'False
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
      Left            =   10155
      TabIndex        =   14
      Top             =   6630
      Width           =   1335
   End
   Begin VB.Frame s 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1485
      Left            =   15
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   2040
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1080
         Width           =   1950
      End
      Begin VB.ComboBox cboMonth 
         Height          =   315
         Left            =   3780
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   720
         Width           =   1950
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2040
         TabIndex        =   5
         Top             =   720
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         InputStyle      =   1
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
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   6705
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdOrg 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   360
         Width           =   315
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10035
         TabIndex        =   8
         Top             =   345
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10035
         TabIndex        =   9
         Top             =   705
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   0
         Left            =   3060
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   360
         Width           =   2640
         _ExtentX        =   4657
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
      Begin EMS.SmartTextBox txtOrg 
         Height          =   315
         Index           =   1
         Left            =   7065
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   360
         Width           =   2640
         _ExtentX        =   4657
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   1
         Left            =   6045
         TabIndex        =   3
         Top             =   360
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   300
         Index           =   0
         Left            =   2040
         TabIndex        =   1
         Top             =   360
         Width           =   630
         _ExtentX        =   1111
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblComputeStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะการสรุปข้อมูล"
         Height          =   195
         Left            =   555
         TabIndex        =   23
         Top             =   1125
         Width           =   1395
      End
      Begin VB.Label lblMonth 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เดือน"
         Height          =   195
         Left            =   3330
         TabIndex        =   22
         Top             =   760
         Width           =   390
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1845
         TabIndex        =   21
         Top             =   760
         Width           =   105
      End
      Begin VB.Label lblToRentOrg 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5685
         TabIndex        =   18
         Top             =   390
         Width           =   315
      End
      Begin VB.Label lblFrRentOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   135
         TabIndex        =   17
         Top             =   390
         Width           =   1860
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   10
      Top             =   6600
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6000
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4905
      Left            =   0
      TabIndex        =   20
      Top             =   1575
      Width           =   11490
      _ExtentX        =   20267
      _ExtentY        =   8652
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      TabKeyBehavior  =   1
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ItemCount       =   1
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS268.frx":0000
      FormatStyle(2)  =   "frmEMSS268.frx":015C
      FormatStyle(3)  =   "frmEMSS268.frx":020C
      FormatStyle(4)  =   "frmEMSS268.frx":02C0
      FormatStyle(5)  =   "frmEMSS268.frx":0398
      FormatStyle(6)  =   "frmEMSS268.frx":0450
      FormatStyle(7)  =   "frmEMSS268.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS268.frx":0550
   End
End
Attribute VB_Name = "frmEMSS268"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS268"
Private Const SCREEN_ID = "EMSS268"
Private Const TITLE_NAME = "สืบค้นการสรุปข้อมูลสถิติเช่า/ใช้ ของศูนย์เครื่องจักรกล"

Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private iMode As Enum_ScrMode
Private bFromLoad As Boolean
Private mRentMonth As String
Private mComputeStatus As String

Private Const STATUS_Y = "Y"
Private Const STATUS_N = "N"
Private Const STATUS_A = "N"
Private Const STATUS_Y_DESC = "สรุปข้อมูลแล้ว"
Private Const STATUS_N_DESC = "ยังไม่สรุป"
Private Const STATUS_A_DESC = "ทั้งหมด"

Private Const CONST_COL_COUNT = 5
Private Const CONST_ORG_CODE = 0
Private Const CONST_ORG_NAME = 1
Private Const CONST_RENT_YEAR = 2
Private Const CONST_RENT_MONTH = 3
Private Const CONST_COMPUTE_STATUS_DESC = 4

'================================== Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกลต้นสังกัด", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกลต้นสังกัด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เดือน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการสรุปข้อมูล", 3, jgexAlignLeft)
   
   m_TotalWidth = 16
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   
   Call mCArray.init(5)
   
   'Call LoadComboBox
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   grdData.Columns(1).Width = 2340
   grdData.Columns(2).Width = 3780
   grdData.Columns(4).Width = 1380
   grdData.Columns(3).Width = 1380
   grdData.Columns(5).Width = 2295
'   mCGridEX.ColumnFormat(CONST_EN_TYPE_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_REMARK + 1) = cfNone

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
'   grdData.Columns(3).Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboMonth_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub



Private Sub cboStatus_Click()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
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
      cmdToFile.Enabled = True
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_From_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS229
   Set frm = New frmEMSS229
   frm.Show vbModal

   
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_id_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim frm As frmEMSS229
   Set frm = New frmEMSS229
   frm.Show vbModal

   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_id_To_Click")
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
   mskOrg(0).Text = gConstOrgFormat
   mskOrg(1).Text = gConstOrgFormat
   mRentMonth = ""
   cboMonth.listindex = 0
   
   cboStatus.listindex = 0
   mComputeStatus = ""
   
   mCArray.Clear
   mCGridEX.Rebind
'   mORG_ID = ""
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub



Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long


   Dim tmpArray As CgrdArray
   Set tmpArray = New CgrdArray
   Call CloneCGridArray(mCArray, tmpArray)
   
   Load frmPreview

   Set mClsReport = New clsRptEMSS268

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
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MycmdSearch_Click()
On Error GoTo ErrHandle

   If Not Validate_Data Then mCArray.Clear: mCGridEX.Rebind: GoTo BEFORE_EXIT
   'If Not LoadData Then mCArray.Clear: mCGridEX.Rebind: cmdPrint.Enabled = False: chkToFile.value = False: Frame3.Enabled = False: GoTo BEFORE_EXIT
   Call LoadData
   cmdPrint.Enabled = True
   Frame3.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdSearch_Click", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle
 '  Dim sFormat As String

   Validate_Data = False
   
'   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
'      sFormat = gConstMachineFormat9
'   Else 'นอกเงินทุน
'      sFormat = gConstMachineFormat8
'   End If
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgID As String
Dim pOrgName As String

   If Trim$(mskOrg(1).Text) = gConstOrgFormat Then mskOrg(1).Text = Trim$(mskOrg(0).Text)
      
   If Trim$(mskOrg(0).Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFrRentOrg.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not Validate_Org(mskOrg(0), , "หน่วยงานต้นสังกัด จาก") Then mLock.UnlockUI: If mskOrg(0).Enabled Then mskOrg(0).SetFocus: GoTo BEFORE_EXIT
      'GET ORG FROM NAME
      If Not modLookup.getOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(0)) Then GoTo BEFORE_EXIT
      txtOrg(0).Text = pOrgName
      
      If Not Validate_Org(mskOrg(1), , "หน่วยงานต้นสังกัด จาก") Then mLock.UnlockUI: If mskOrg(1).Enabled Then mskOrg(1).SetFocus: GoTo BEFORE_EXIT
      'GET TO ORG NAME
      If Not modLookup.getOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(1)) Then GoTo BEFORE_EXIT
      txtOrg(1).Text = pOrgName
   End If
      
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtYear.Text)) < 4 Then
      Call GetResMsg(0, GetMsg(No_Data_Match, lblYear.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CheckOrgFromTo(mskOrg(0).Text, mskOrg(1).Text, "ศูนย์เครื่องจักรกลจาก", "ศูนย์เครื่องจักรกลถึง") Then
      mLock.UnlockUI
      If mskOrg(0).Enabled Then mskOrg(0).SetFocus
      GoTo BEFORE_EXIT
   End If


   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData() As String, pDataReturn() As String
   Dim i As Long, lngRowCount As Long, lngColCount As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
   Dim cls As clsPipeData

   Dim pOrgCode As String: Dim pOrgName As String
   Dim pRentYear As String: Dim pRentMonth As String
   Dim pComputeStatusDesc As String
   
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc

   If Not AddVarData(pSASD) Then GoTo BEFORE_EXIT
   
   ' *** Call Service ***
   If Not CallService(gSASc, "E2_SrhRent", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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
   
   Set cls = New clsPipeData
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(CONST_ORG_CODE, "ORG_CODE")
   Call cls.SetValue(CONST_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(CONST_RENT_YEAR, "RENT_YEAR")
   Call cls.SetValue(CONST_RENT_MONTH, "RENT_MONTH")
   Call cls.SetValue(CONST_COMPUTE_STATUS_DESC, "COMPUTE_STATUS")

   
   For i = 0 To lngRowCount - 1
      'Call GetData_Record_Array(gSASc, rcode, pDataReturn, i)
      pOrgCode = cls.GetValue(CONST_ORG_CODE)
      pOrgName = cls.GetValue(CONST_ORG_NAME)
      pRentYear = cls.GetValue(CONST_RENT_YEAR)
      pRentMonth = cls.GetValue(CONST_RENT_MONTH)
      pComputeStatusDesc = cls.GetValue(CONST_COMPUTE_STATUS_DESC)
    
    

      Select Case pComputeStatusDesc
         Case COMPUTE_STATUS_C: pComputeStatusDesc = COMPUTE_STATUS_C_DESC
         Case COMPUTE_STATUS_O: pComputeStatusDesc = COMPUTE_STATUS_O_DESC
         Case COMPUTE_STATUS_R: pComputeStatusDesc = COMPUTE_STATUS_R_DESC
         Case COMPUTE_STATUS_D: pComputeStatusDesc = COMPUTE_STATUS_D_DESC
         Case COMPUTE_STATUS_U: pComputeStatusDesc = COMPUTE_STATUS_U_DESC
      End Select
      
   
      pData(CONST_ORG_CODE) = pOrgCode
      pData(CONST_ORG_NAME) = pOrgName
      pData(CONST_RENT_YEAR) = pRentYear
      pData(CONST_RENT_MONTH) = LongMonthTH(val(pRentMonth))
      pData(CONST_COMPUTE_STATUS_DESC) = pComputeStatusDesc
      mCArray.Add pData
   Next i

   mCGridEX.Rebind
   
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
   Dim pRentOrgCodeFrom As String: Dim pRentOrgCodeTo As String
   Dim pRentYear As String: Dim pRentMonth As String
   Dim pComputeStatusDesc As String
   Dim pBudgetEquipType As String
'   Dim pformat As String
   
   AddVarData = False

   pRentOrgCodeFrom = ""
   pRentOrgCodeTo = ""
   pRentYear = ""
   pRentMonth = ""
   pComputeStatusDesc = ""


   Select Case cboStatus.Text
      Case COMPUTE_STATUS_C_DESC: pComputeStatusDesc = COMPUTE_STATUS_C
      Case COMPUTE_STATUS_O_DESC: pComputeStatusDesc = COMPUTE_STATUS_O
      Case COMPUTE_STATUS_R_DESC: pComputeStatusDesc = COMPUTE_STATUS_R
      Case COMPUTE_STATUS_D_DESC: pComputeStatusDesc = COMPUTE_STATUS_D
      Case COMPUTE_STATUS_U_DESC: pComputeStatusDesc = COMPUTE_STATUS_U
      Case STATUS_A_DESC: pComputeStatusDesc = ""
   End Select

   pBudgetEquipType = gCurrBudgetEquipType
   pRentOrgCodeFrom = Format_Org(Trim$(mskOrg(0).Text), False)
   pRentYear = Trim$(txtYear.Text)
   If Trim$(mskOrg(1).Text) <> gConstOrgFormat Then pRentOrgCodeTo = Format_Org(Trim$(mskOrg(1).Text), False)
   If mRentMonth <> "" Then pRentMonth = mRentMonth
   
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT


   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", pBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_FROM", pRentOrgCodeFrom) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_YEAR", pRentYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ORG_TO", pRentOrgCodeTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_MONTH", pRentMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "COMPUTE_STATUS", pComputeStatusDesc) Then GoTo BEFORE_EXIT

   
   AddVarData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVarData")
   Err.Raise gErrhandler.LastErrNo, "AddVarData", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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
      cmdToFile.Enabled = True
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

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   
   Call initCombo
   
   mRentMonth = ""
   mComputeStatus = ""
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrg(0).Text = gUser.Org_Name
   
   bFromLoad = True




   cboStatus.AddItem STATUS_A_DESC
   cboStatus.AddItem COMPUTE_STATUS_O_DESC
   cboStatus.AddItem COMPUTE_STATUS_R_DESC
   cboStatus.AddItem COMPUTE_STATUS_C_DESC
   cboStatus.AddItem COMPUTE_STATUS_D_DESC
   cboStatus.AddItem COMPUTE_STATUS_U_DESC
   cboStatus.listindex = 0
   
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

Private Sub initCombo()
   Call AddTextDate
End Sub

Private Sub AddTextDate()
   Dim i As Integer
   On Error Resume Next

   Call InitializeDateData ' เรียกเดือนออกมาแสดง
   With cboMonth
      .Clear
      .AddItem ""
      For i = 1 To 12
         .AddItem LongMonthTH(i)
      Next

   End With
End Sub

Private Sub cboMonth_LostFocus()
On Error GoTo ErrHandle
   Dim pRentMonth As String
   
   pRentMonth = ""
   
   pRentMonth = cboMonth.listindex
   If pRentMonth > 0 Then
      If Len(pRentMonth) = 1 Then
            pRentMonth = "0" & CStr(val(pRentMonth))
      Else
         pRentMonth = CStr(val(pRentMonth))
      End If
   Else
      pRentMonth = ""
   End If
   
'   If pRentMonth > 0 Then
'      If Len(pRentMonth) = 1 Then
'         If pRentMonth = "9" Then
'            pRentMonth = CStr(val(pRentMonth) + 1)
'         Else
'            pRentMonth = "0" & CStr(val(pRentMonth) + 1)
'         End If
'      Else
'         pRentMonth = CStr(val(pRentMonth) + 1)
'      End If
'   Else
'      pRentMonth = ""
'   End If
   
   mRentMonth = pRentMonth

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboMonth_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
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

'==================================== Button ====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub





' ********************************* RENT_ORG *****************************
Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrg(Index).Text = ""
  ' mORG_ID = ""
   mCArray.Clear
   mCGridEX.Rebind
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrg(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim pOrgID As String
Dim pOrgCode As String
Dim pOrgSubCode As String
Dim pOrgName As String

Dim sSERVICE_OPTION As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mskOrg(Index).Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      
      If Not Validate_Org(mskOrg(Index), , "หน่วยงานต้นสังกัด") Then
         mLock.UnlockUI
         If mskOrg(Index).Enabled Then
            mskOrg(Index).SetFocus
            GoTo BEFORE_EXIT
            End If
      End If
      
      'If chkOrg_int = Check_True Then sSERVICE_OPTION = "I" Else sSERVICE_OPTION = "E"
      sSERVICE_OPTION = "I"
      
      If Not modLookup.getOrg(pOrgCode, pOrgSubCode, pOrgID, pOrgName, mskOrg(Index)) Then GoTo BEFORE_EXIT
    
      mskOrg(Index).Text = pOrgCode & "-" & pOrgSubCode
      txtOrg(Index).Text = pOrgName
      'mOrgId(Index) = pOrgID
      
      'If Not LoadDataOrg(mskOrg(Index), "หน่วยงานต้นสังกัด", sOrg_name, sORG_ID, sSERVICE_OPTION) Then mLock.UnlockUI: If mskOrg(Index).Enabled Then mskOrg(Index).SetFocus: GoTo BEFORE_EXIT
      'txtOrg(Index).Text = sOrg_name
     ' mORG_ID = sOrg_ID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrg_Click(Index As Integer)

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call LoadDataOrgList(mskOrg(Index), txtOrg(Index))
   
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

Private Sub LoadDataOrgList(ByRef txt As control, ByRef txtName As control)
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
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrgList")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrgList", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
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
