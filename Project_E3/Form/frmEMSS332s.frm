VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS332s 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาตารางการบำรุงรักษาและบริการหล่อลื่น"
   ClientHeight    =   4950
   ClientLeft      =   1440
   ClientTop       =   3045
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4950
   ScaleWidth      =   8310
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   335
      Left            =   7100
      TabIndex        =   12
      Top             =   4560
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   335
      Left            =   100
      TabIndex        =   11
      Top             =   4560
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1740
      Left            =   100
      TabIndex        =   0
      Top             =   100
      Width           =   8100
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   2460
         Style           =   2  'Dropdown List
         TabIndex        =   17
         Top             =   1320
         Width           =   1995
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   315
         Left            =   4170
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   600
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   5790
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   960
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3690
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   960
         Width           =   365
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   335
         Left            =   6820
         TabIndex        =   9
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   335
         Left            =   6820
         TabIndex        =   8
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2460
         TabIndex        =   1
         Top             =   240
         Width           =   2085
         _ExtentX        =   3678
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         ForeColor       =   -2147483630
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
         Height          =   315
         Index           =   0
         Left            =   2460
         TabIndex        =   4
         Top             =   960
         Width           =   1200
         _ExtentX        =   2117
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
         Left            =   4560
         TabIndex        =   6
         Top             =   960
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineNo 
         Height          =   315
         Left            =   2460
         TabIndex        =   2
         Top             =   600
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         Height          =   195
         Index           =   2
         Left            =   1920
         TabIndex        =   18
         Top             =   1380
         Width           =   465
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   825
         TabIndex        =   16
         Top             =   660
         Width           =   1560
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   195
         Index           =   1
         Left            =   4215
         TabIndex        =   15
         Top             =   1020
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ให้บริการจาก"
         Height          =   195
         Index           =   0
         Left            =   1140
         TabIndex        =   14
         Top             =   1020
         Width           =   1245
      End
      Begin VB.Label lblP608ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.6-08"
         Height          =   195
         Left            =   1500
         TabIndex        =   13
         Top             =   300
         Width           =   885
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2595
      Left            =   100
      TabIndex        =   10
      Top             =   1890
      Width           =   8100
      _ExtentX        =   14288
      _ExtentY        =   4577
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      DatabaseName    =   "0"
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp7        =   0
      ColumnsCount    =   5
      Column(1)       =   "frmEMSS332s.frx":0000
      Column(2)       =   "frmEMSS332s.frx":014C
      Column(3)       =   "frmEMSS332s.frx":0280
      Column(4)       =   "frmEMSS332s.frx":03AC
      Column(5)       =   "frmEMSS332s.frx":04D8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS332s.frx":05EC
      FormatStyle(2)  =   "frmEMSS332s.frx":0748
      FormatStyle(3)  =   "frmEMSS332s.frx":07F8
      FormatStyle(4)  =   "frmEMSS332s.frx":08AC
      FormatStyle(5)  =   "frmEMSS332s.frx":0984
      FormatStyle(6)  =   "frmEMSS332s.frx":0A3C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS332s.frx":0B1C
   End
End
Attribute VB_Name = "frmEMSS332s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mAdd As Boolean
Private mCGridEx As CGridEX
Private mCArray As CGrdArray
Private mMP As String
Private mSelect As Boolean
Private mServiceTableID As String
Private mServiceTableDetailID As String
Private mDohNo As String
Private mDocNO As String
Private mDohID As String
Private mDocSTATUS As String
Private mClickData As Boolean
Private mP608Date As String

Private Const CONST_COL_COUNT = 12
Private Const CONST_P608_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_DOC_DATE = 2
Private Const CONST_METER_DEFINE = 3
Private Const CONST_METER_ACTUAL_TD = 4
Private Const CONST_Doc_Status = 5

Private Const CONST_SERVICE_TABLE_ID = 6
Private Const CONST_SERVICE_ORDER_D_ID = 7
Private Const CONST_SERVICE_CODE = 8
Private Const CONST_DOH_ID = 9

Private Const CONST_METER_ACTUAL_T = 10
Private Const CONST_METER_ACTUAL_D = 11

Private Const CONST_DOC_OPEN_STATUS_NAME = "ยังไม่ปิด"
Private Const CONST_DOC_CLOSE_STATUS_NAME = "ปิดแล้ว"
Private mDOH_ID As String

Private Const TITLE_NAME As String = "ค้นหาตารางการบำรุงรักษาและบริการหล่อลื่น"
Private Const TITLE_NAME2 As String = "ค้นหาใบสั่งการบริการหล่อลื่น"
Private Const MODULE_NAME As String = "frmEMSS332s"
Private mLock As clsLockUI

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   txtDocNo.Text = ""
   Call ClearMsk_DOH_Code(mskMachineNo)
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   
   Call ClearGrid
   cmdSelect.Enabled = False
   
   Me.Enabled = True
   If txtDocNo.Enabled Then
      txtDocNo.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(index))
   Me.Enabled = True
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If Not VAlidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchServiceTable Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchServiceTable() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strT As String
   Dim strD As String
   
   Dim cls As clsPipeData

   SearchServiceTable = False
   
   If mAdd Then
      strServiceName = "E3_SrhServiceOrderEquip"
   Else
      strServiceName = "E3_SrhServiceTable"
   End If
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO", ReplaceStarWithPercent(Trim$(txtDocNo.Text), strLike)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "P6-08_NO_LIKE", strLike) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskMachineNo.Text = gConstMachineFormat8 Or mskMachineNo.Text = gConstMachineFormat9 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", "") Then
         GoTo BEFORE_EXIT
      End If
   Else
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(mskMachineNo.Text, False)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "START_DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "END_DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOC_STATUS", EncodeDocStatus(cboStatus.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = Val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   Set cls = New clsPipeData
   
   With cls
      
      If Not cls.init(gSASc, ColumnPipe, lngRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_P608_NO, "P608_NO")
      Call .SetValue(CONST_DOH_NO, "DOH_NO")
      Call .SetValue(CONST_DOC_DATE, "DOC_DATE")
      Call .SetValue(CONST_METER_DEFINE, "METER_DEFINE")
      Call .SetValue(CONST_METER_ACTUAL_T, "METER_ACTUAL_T")
      Call .SetValue(CONST_METER_ACTUAL_D, "METER_ACTUAL_D")
      Call .SetValue(CONST_SERVICE_TABLE_ID, "SERVICE_TABLE_ID")
      Call .SetValue(CONST_SERVICE_ORDER_D_ID, "SERVICE_ORDER_D_ID")
      Call .SetValue(CONST_SERVICE_CODE, "SERVICE_CODE")
      Call .SetValue(CONST_DOH_ID, "DOH_ID")
      Call .SetValue(CONST_Doc_Status, "DOC_STATUS")
   
      For i = 1 To lngRecordCount
      
         lngRow = i - 1
           
         pData(CONST_P608_NO) = .GetValue(CONST_P608_NO)
         pData(CONST_DOH_NO) = Format_Machine(.GetValue(CONST_DOH_NO), True)
         
         pData(CONST_DOC_DATE) = UserDateToThai(.GetValue(CONST_DOC_DATE), True)
         pData(CONST_METER_DEFINE) = .GetValue(CONST_METER_DEFINE)
         
         strT = .GetValue(CONST_METER_ACTUAL_T)
         strD = .GetValue(CONST_METER_ACTUAL_D)
         pData(CONST_METER_ACTUAL_TD) = FormatMeter(strT, strD)
         
         pData(CONST_SERVICE_TABLE_ID) = .GetValue(CONST_SERVICE_TABLE_ID)
         pData(CONST_SERVICE_ORDER_D_ID) = .GetValue(CONST_SERVICE_ORDER_D_ID)
         pData(CONST_SERVICE_CODE) = .GetValue(CONST_SERVICE_CODE)
         pData(CONST_DOH_ID) = .GetValue(CONST_DOH_ID)
         pData(CONST_Doc_Status) = DecodeDocStatus(.GetValue(CONST_Doc_Status))
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
         
      Next i
   
   End With
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   SearchServiceTable = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchServiceTable")
   err.Raise gErrhandler.LastErrNo, "SearchServiceTable", gErrhandler.LastErrMsg
End Function

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   VAlidateData = False
   
   If (mskMachineNo.Text = gConstMachineFormat8 Or mskMachineNo.Text = gConstMachineFormat9) And _
      Len(txtDocNo.Text) = 0 And mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate Then
         MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.Enabled = True
         If txtDocNo.Enabled Then
            txtDocNo.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
   
   If Not Validate_MskMachine(mskMachineNo, False, "หมายเลขเครื่องจักรกล") Then
      Me.Enabled = True
      If mskMachineNo.Enabled Then
         mskMachineNo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "จากวันที่", , False) Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึงวันที่", , False) Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(0).Text, mskDate(1), "จากวันที่", "ถึงวันที่") Then
      Me.Enabled = True
      If mskDate(0).Enabled Then
         mskDate(0).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectServiceTable

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectServiceTable()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
      
   mSelect = True
   mServiceTableID = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_TABLE_ID)
   mDocNO = mCArray.data(grdData.RowIndex(grdData.row), CONST_P608_NO)
   mP608Date = mCArray(grdData.row, CONST_DOC_DATE)
   mServiceTableDetailID = mCArray.data(grdData.RowIndex(grdData.row), CONST_SERVICE_ORDER_D_ID)
   mDohNo = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   mDohID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   mDocSTATUS = mCArray.data(grdData.RowIndex(grdData.row), CONST_Doc_Status)
   Me.Hide

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectServiceTable")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Call InitGrid

   If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
      mskMachineNo.Mask = gConstMachineMask8
   Else
      mskMachineNo.Mask = gConstMachineMask9
   End If

   If mAdd Then
      Me.Caption = TITLE_NAME2 & " [" & SCREENNO(MODULE_NAME) & "]"
      lblStatus(2).Visible = False
      cboStatus.Visible = False
   Else
      Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   End If

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   
   cboStatus.Clear
   cboStatus.AddItem "ยังไม่ปิด"
   cboStatus.AddItem "ปิดแล้ว"
   cboStatus.AddItem "ทั้งหมด"
   cboStatus.listindex = 2
   
   cmdSelect.Enabled = False
   
   Screen.MousePointer = vbDefault
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-08", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ที่ครบกำหนด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ที่ให้บริการ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter, , , IIf(mAdd, False, True))
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_TABLE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_TYPE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "SERVICE_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 17

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS332s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   SelectDOH = False

   Dim strNo As String

   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
   
      strNo = Format_Machine(frmEMSS_301.gDOH_NO, False)
      If Len(strNo) = 8 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.Gov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.Gov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      ElseIf Len(strNo) = 9 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.NonGov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.NonGov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      End If
      
      mDOH_ID = frmEMSS_301.gDOH_ID
      mskMachineNo.Text = frmEMSS_301.gDOH_NO
      
   End If

   SelectDOH = True

BEFORE_EXIT:
   Unload frmEMSS_301
   Me.Enabled = True
   If mskMachineNo.Enabled Then
      mskMachineNo.SetFocus
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SelectServiceTable

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      Call SelectServiceTable
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate(index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMachineNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMachineNo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
'   If Not SelectDOH Then
'      GoTo BEFORE_EXIT
'   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMachineNo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function EncodeDocStatus(index As Integer) As String
On Error GoTo ErrHandle

   Select Case index
      Case 0   'ยังไม่ปิด
         EncodeDocStatus = CONST_DOC_STATUS_OPEN
      Case 1   'ปิดแล้ว
         EncodeDocStatus = CONST_DOC_STATUS_CLOSE
      Case 2   'ทั้งหมด
         EncodeDocStatus = ""
      Case Else
         EncodeDocStatus = ""
   End Select

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "EncodeDocStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeDocStatus(Status As String) As String
On Error GoTo ErrHandle
   
   Select Case Status
      Case CONST_DOC_STATUS_OPEN
         DecodeDocStatus = CONST_DOC_OPEN_STATUS_NAME
      Case CONST_DOC_STATUS_CLOSE
         DecodeDocStatus = CONST_DOC_CLOSE_STATUS_NAME
      Case Else
         DecodeDocStatus = ""
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeDocStatus")
   err.Raise gErrhandler.LastErrNo, "DecodeDocStatus", gErrhandler.LastErrMsg
End Function

Public Property Get gSelect() As Boolean
   gSelect = mSelect
End Property

Public Property Get DocNo() As String
   DocNo = mDocNO
End Property

Public Property Get P608Date() As String
   P608Date = mP608Date
End Property

Public Property Get ServiceTableID() As String
   ServiceTableID = mServiceTableID
End Property

Public Property Get DohNo() As String
   DohNo = mDohNo
End Property

Public Property Get DohID() As String
   DohID = mDohID
End Property

Public Property Get docStatus() As String
   docStatus = mDocSTATUS
End Property

Public Property Get ServiceTalbleDetailID() As String
   ServiceTalbleDetailID = mServiceTableDetailID
End Property

Public Property Let Add(pBln As Boolean)
   mAdd = pBln
End Property

