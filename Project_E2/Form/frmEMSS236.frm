VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS236 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6075
   ClientLeft      =   225
   ClientTop       =   2010
   ClientWidth     =   10530
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6075
   ScaleWidth      =   10530
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1515
      Left            =   60
      TabIndex        =   13
      Top             =   0
      Width           =   10395
      Begin VB.ComboBox cboAppr 
         Height          =   315
         Left            =   5220
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   1050
         Width           =   1785
      End
      Begin VB.CommandButton cmdFindDOH 
         Caption         =   "..."
         Height          =   300
         Left            =   4005
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   1050
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   6585
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   690
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   4005
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   690
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8820
         TabIndex        =   8
         Top             =   285
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8820
         TabIndex        =   9
         Top             =   660
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDoc_no 
         Height          =   315
         Left            =   2640
         TabIndex        =   0
         Top             =   300
         Width           =   1755
         _ExtentX        =   3096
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   2640
         TabIndex        =   1
         Top             =   690
         Width           =   1335
         _ExtentX        =   2355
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
         Left            =   5220
         TabIndex        =   3
         Top             =   690
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDOHNo 
         Height          =   300
         Left            =   2640
         TabIndex        =   5
         Top             =   1050
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblAappname 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   4440
         TabIndex        =   18
         Top             =   1080
         Width           =   675
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   975
         TabIndex        =   17
         Top             =   1110
         Width           =   1560
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4740
         TabIndex        =   16
         Top             =   750
         Width           =   360
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่จัดทำเอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1335
         TabIndex        =   15
         Top             =   750
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบโอนย้าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1335
         TabIndex        =   14
         Top             =   360
         Width           =   1125
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   5625
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9255
      TabIndex        =   12
      Top             =   5625
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   4005
      Left            =   60
      TabIndex        =   10
      Top             =   1560
      Width           =   10395
      _ExtentX        =   18336
      _ExtentY        =   7064
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS236.frx":0000
      Column(2)       =   "frmEMSS236.frx":016C
      Column(3)       =   "frmEMSS236.frx":0288
      Column(4)       =   "frmEMSS236.frx":03AC
      Column(5)       =   "frmEMSS236.frx":04D0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS236.frx":05F8
      FormatStyle(2)  =   "frmEMSS236.frx":0754
      FormatStyle(3)  =   "frmEMSS236.frx":0804
      FormatStyle(4)  =   "frmEMSS236.frx":08B8
      FormatStyle(5)  =   "frmEMSS236.frx":0990
      FormatStyle(6)  =   "frmEMSS236.frx":0A48
      ImageCount      =   0
      PrinterProperties=   "frmEMSS236.frx":0B28
   End
End
Attribute VB_Name = "frmEMSS236"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS236"
Private Const SCREEN_ID = "EMSS236"
Private Const TITLE_NAME = "ค้นหาเลขที่หนังสืออนุมัติการโอนย้ายเครื่องจักรกล"
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const CONST_COL_COUNT = 10
Private Const CONST_DOC_NO = 0
Private Const CONST_TRANS_DATE = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_TRANS_NAME = 3
Private Const CONST_REC_NAME = 4
Private Const CONST_STATUS_TRAN = 5


Private Const CONST_FROM_ORG_ID = 6
Private Const CONST_TRANS_ORG_CODE = 7
Private Const CONST_TO_ORG_ID = 8
Private Const CONST_REC_ORG_CODE = 9


Private Const S_FLAG_O_DESC = "จัดทำข้อมูล"
Private Const S_FLAG_S_DESC = "อนุมัติส่งแล้ว"
Private Const S_FLAG_C_DESC = "ตรวจรับแล้ว"
Private Const S_FLAG_A_DESC = "ทั้งหมด"
Private Const S_FLAG_O = "O"
Private Const S_FLAG_S = "S"
Private Const S_FLAG_C = "C"
Private Const S_FLAG_A = ""

Private Const F_APPR_YES = "C"
Private Const F_APPR_NO = "I" '
Private Const F_APPR_ALL = "A"
Private Const N_APPR_YES = "รับโอนแล้ว"
Private Const N_APPR_NO = "ยังไม่รับโอน" '
Private Const N_APPR_ALL = "ทั้งหมด"
Private m_Cancel As Boolean
Private mDoc_no As String
Private mOption As String

Public Property Let letOption(pData As String)
   mOption = pData
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDOC_NO() As String
   gDOC_NO = mDoc_no
End Property

Private Sub cboAppr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


      mArray.Clear
      mGridEX.Rebind
      cmdChoose.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAppr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboAppr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

      mArray.Clear
      mGridEX.Rebind
      cmdChoose.Enabled = False
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboAppr_Click")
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
Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

   Unload Me
   m_Cancel = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdEnd_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(MskDate(Index))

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

Private Sub cmdFindDOH_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
Set frm = New frmEMSS128
   
   Load frm
   
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mskDOHNo.Text = frm.DOH_NO
   End If
   
   Unload frm

Set frm = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindDOH_Click")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then mArray.Clear: mGridEX.DataClear: mLock.UnlockUI: txtDoc_no.SetFocus: GoTo BEFORE_EXIT
   cmdChoose.Enabled = True
   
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
Private Sub SetSelectAppr()
On Error GoTo ErrHandle

   cboAppr.Clear
   If mOption = "1" Then
      ReDim mCboAppr(3, 1) As String
      With cboAppr
         .AddItem S_FLAG_O_DESC
         .AddItem S_FLAG_S_DESC
         .AddItem S_FLAG_C_DESC
         .AddItem S_FLAG_A_DESC
      End With
      mCboAppr(0, 0) = S_FLAG_O
      mCboAppr(0, 1) = S_FLAG_O_DESC
      mCboAppr(1, 0) = S_FLAG_S
      mCboAppr(1, 1) = S_FLAG_S_DESC
      mCboAppr(2, 0) = S_FLAG_C
      mCboAppr(2, 1) = S_FLAG_C_DESC
      mCboAppr(3, 0) = S_FLAG_A
      mCboAppr(3, 1) = S_FLAG_A_DESC
      cboAppr.listindex = 3
   ElseIf mOption = "2" Then
      ReDim mCboAppr(2, 1) As String
      With cboAppr
         .AddItem N_APPR_YES
         .AddItem N_APPR_NO
         .AddItem N_APPR_ALL
      End With
      mCboAppr(0, 0) = F_APPR_YES
      mCboAppr(0, 1) = N_APPR_YES
      mCboAppr(1, 0) = F_APPR_NO
      mCboAppr(1, 1) = N_APPR_NO
      mCboAppr(2, 0) = F_APPR_ALL
      mCboAppr(2, 1) = N_APPR_ALL
      cboAppr.listindex = 1
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetSelectAppr")
   Err.Raise gErrhandler.LastErrNo, "SetSelectAppr", gErrhandler.LastErrMsg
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
   m_Cancel = True
   cmdChoose.Enabled = False
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   If BUDGET_EQUIP_TYPE = gBudgetEquipType.Gov_Code Then
      mskDOHNo.Mask = gConstMachineMask8
   Else
      mskDOHNo.Mask = gConstMachineMask9
   End If
   
   Call SetSelectAppr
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = MskDate(0).Name Or obj.Name = MskDate(1).Name Then
            obj.Text = gConstMskDate
         ElseIf obj.Name = mskDOHNo.Name Then
            If BUDGET_EQUIP_TYPE = gBudgetEquipType.Gov_Code Then
               obj.Text = gConstMachineFormat8
            ElseIf BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code Then
               obj.Text = gConstMachineFormat9
            End If
         End If
      End If
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   cboAppr.listindex = -1
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS236 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub GridPolice_DblClick()
On Error GoTo ErrHandle


   If Not MyChooseClick Then GoTo BEFORE_EXIT
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridPolice_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridPolice_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   
   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridPolice_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle

      mArray.Clear
      mGridEX.Rebind
      cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "mskDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub mskDohNo_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   
   cmdChoose.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDOHNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDOHNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDOHNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtDoc_no)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtDoc_no_GotFocus", gErrhandler.LastErrMsg
End Sub
Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridPolice, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่โอนย้าย", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำเอกสาร", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศุนย์เครื่องจักรกลผู้โอน", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศุนย์เครื่องจักรกลผู้รับโอน", 5, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignLeft)
m_TotalWidth = 16
   
Call CrateGrid(GridPolice, m_GXColumns, m_TotalWidth, 480)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridPolice, mArray, , False)

mGridEX.ColumnFormat(CONST_DOC_NO + 1) = cfNone
mGridEX.ColumnFormat(CONST_TRANS_DATE + 1) = cfNone
mGridEX.ColumnFormat(CONST_DOC_DATE + 1) = cfNone
mGridEX.ColumnFormat(CONST_TRANS_NAME + 1) = cfNone
mGridEX.ColumnFormat(CONST_REC_NAME + 1) = cfNone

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
Dim pData() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim tmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim cls As clsPipeData

Dim sDohNo As String

Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   If BUDGET_EQUIP_TYPE = gBudgetEquipType.Gov_Code Then
      If Not Trim$(mskDOHNo.Text) = gConstMachineFormat8 Then
         sDohNo = Replace$(mskDOHNo.Text, "-", "")
      End If
   ElseIf BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code Then
      If Not Trim$(mskDOHNo.Text) = gConstMachineFormat9 Then
         sDohNo = Replace$(mskDOHNo.Text, "-", "")
      End If
   End If
   
   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   If mOption = "1" Then
   
      If cboAppr.Text = S_FLAG_O_DESC Then
         If Not SASDAddVar(gSASc, pSASD, "S_FLAG_REC", S_FLAG_O) Then GoTo BEFORE_EXIT
      ElseIf cboAppr.Text = S_FLAG_S_DESC Then
         If Not SASDAddVar(gSASc, pSASD, "S_FLAG_REC", S_FLAG_S) Then GoTo BEFORE_EXIT
      ElseIf cboAppr.Text = S_FLAG_C_DESC Then
         If Not SASDAddVar(gSASc, pSASD, "S_FLAG_REC", S_FLAG_C) Then GoTo BEFORE_EXIT
      End If
      
   ElseIf mOption = "2" Then
      If cboAppr.Text = N_APPR_YES Then
         If Not SASDAddVar(gSASc, pSASD, "R_FLAG_REC", F_APPR_YES) Then GoTo BEFORE_EXIT
      ElseIf cboAppr.Text = N_APPR_NO Then
         If Not SASDAddVar(gSASc, pSASD, "R_FLAG_REC", F_APPR_NO) Then GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", mOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_LEVEL", gUser.Org_Level) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CENTER", gUser.Org_Center) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT

   sDOC_NO = ReplaceStarWithPercent(Trim$(txtDoc_no.Text), sDoc_no_like)
   If Not SASDAddVar(gSASc, pSASD, "DOC_NO_LIKE", sDoc_no_like) Then GoTo BEFORE_EXIT
   If Trim$(txtDoc_no.Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   End If
   If MskDate(0).Text <> gConstMskDate Then
      sDateFrom = DateDMY2YMD(Trim$(MskDate(0).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_FROM", sDateFrom) Then GoTo BEFORE_EXIT
   End If
   If MskDate(1).Text <> gConstMskDate Then
      sDateTo = DateDMY2YMD(Trim$(MskDate(1).Text))
      If Not SASDAddVar(gSASc, pSASD, "DOC_DATE_TO", sDateTo) Then GoTo BEFORE_EXIT

   End If
   
   If Not sDohNo = "" Then
      If Not SASDAddVar(gSASc, pSASD, "DOH_NO", sDohNo) Then GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E2_LstTransEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)
   
   
   Set cls = New clsPipeData
   
   If Not cls.init(gSASc, ColumnPipe, lngRowCount, CONST_COL_COUNT, rcode) Then GoTo BEFORE_EXIT


   Call cls.SetValue(CONST_DOC_NO, "DOC_NO")
   Call cls.SetValue(CONST_TRANS_DATE, "TRANS_DATE")
   Call cls.SetValue(CONST_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(CONST_TRANS_NAME, "TRANS_NAME")
   Call cls.SetValue(CONST_REC_NAME, "REC_NAME")
   Call cls.SetValue(CONST_STATUS_TRAN, "FLAG_REC")
   Call cls.SetValue(CONST_FROM_ORG_ID, "FROM_ORG_ID")
   Call cls.SetValue(CONST_TRANS_ORG_CODE, "TRANS_ORG_CODE")
   Call cls.SetValue(CONST_TO_ORG_ID, "TO_ORG_ID")
   Call cls.SetValue(CONST_REC_ORG_CODE, "REC_ORG_CODE")




   ReDim pDataReturn(lngColCount - 1) As String
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
    
      pData(CONST_DOC_NO) = cls.GetValue(CONST_DOC_NO)
      pData(CONST_TRANS_DATE) = ThaiDate(cls.GetValue(CONST_TRANS_DATE))
      pData(CONST_DOC_DATE) = UserDateToThai(cls.GetValue(CONST_DOC_DATE))
      pData(CONST_TRANS_NAME) = Format_Org(cls.GetValue(CONST_TRANS_ORG_CODE)) & " " & cls.GetValue(CONST_TRANS_NAME)
      pData(CONST_REC_NAME) = Format_Org(cls.GetValue(CONST_REC_ORG_CODE)) & " " & cls.GetValue(CONST_REC_NAME)
      tmp = cls.GetValue(CONST_STATUS_TRAN)
      If mOption = "2" Then
         If tmp = "C" Then
            pData(CONST_STATUS_TRAN) = "รับโอนแล้ว"
         Else
            pData(CONST_STATUS_TRAN) = "ยังไม่รับโอน"
         End If
      ElseIf mOption = "1" Then
      
         If tmp = S_FLAG_O Then
            pData(CONST_STATUS_TRAN) = S_FLAG_O_DESC
         ElseIf tmp = S_FLAG_S Then
            pData(CONST_STATUS_TRAN) = S_FLAG_S_DESC
         ElseIf tmp = S_FLAG_C Then
            pData(CONST_STATUS_TRAN) = S_FLAG_C_DESC
         End If
         
      End If
      
      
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
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sFormat As String

   ValidateData = False

   If Trim$(txtDoc_no.Text) = "" And MskDate(0).Text = gConstMskDate _
      And MskDate(1).Text = gConstMskDate _
      And (mskDOHNo.Text = gConstMachineFormat8 Or mskDOHNo.Text = gConstMachineFormat9) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDoc_no.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(MskDate(0).Text, False, , "วันที่จัดทำเอกสาร", , False) Then
      mLock.UnlockUI
      MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not Validate_Date(MskDate(1).Text, False, , "ถึง", , False) Then
      mLock.UnlockUI
      MskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(MskDate(0).Text, MskDate(1).Text, "วันที่จัดทำเอกสาร", " ถึง ", False, False) Then
      mLock.UnlockUI
      MskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(MskDate(0).Text, MskDate(1), Label2.Caption, "วันที่ถึง") Then
      mLock.UnlockUI
      If MskDate(0).Enabled Then
         MskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If BUDGET_EQUIP_TYPE = gBudgetEquipType.Gov_Code Then
      If Not mskDOHNo.Text = gConstMachineFormat8 Then
         If Not Len(Replace$(mskDOHNo.Text, "-", "")) = 8 Then
            Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDOHNo.Visible And mskDOHNo.Enabled Then
               mskDOHNo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   ElseIf BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code Then
      If Not mskDOHNo.Text = gConstMachineFormat9 Then
         If Not Len(Replace$(mskDOHNo.Text, "-", "")) = 9 Then
            Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskDOHNo.Visible And mskDOHNo.Enabled Then
               mskDOHNo.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mDoc_no = mArray.data(GridPolice.RowIndex(GridPolice.row), CONST_DOC_NO)
      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function
