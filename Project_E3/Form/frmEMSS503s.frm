VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS503s 
   BackColor       =   &H80000005&
   Caption         =   "ค้นหาแผนซ่อมปรับปรุงสภาพ"
   ClientHeight    =   5220
   ClientLeft      =   4005
   ClientTop       =   510
   ClientWidth     =   9195
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   5220
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOk 
      Caption         =   "ตกลง"
      Height          =   390
      Left            =   60
      TabIndex        =   7
      Top             =   4740
      Width           =   1100
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   390
      Left            =   8070
      TabIndex        =   8
      Top             =   4740
      Width           =   1100
   End
   Begin VB.Frame fra1 
      BackColor       =   &H80000005&
      Height          =   1155
      Left            =   60
      TabIndex        =   9
      Top             =   60
      Width           =   9075
      Begin VB.OptionButton optA 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ทั้งหมด"
         Height          =   255
         Left            =   4860
         TabIndex        =   3
         Top             =   720
         Width           =   1005
      End
      Begin VB.OptionButton optN 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ระหว่างปี"
         Height          =   255
         Left            =   3540
         TabIndex        =   2
         Top             =   720
         Width           =   1005
      End
      Begin VB.OptionButton optY 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประจำปี"
         Height          =   255
         Left            =   2280
         TabIndex        =   1
         Top             =   720
         Width           =   1005
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   360
         Left            =   7890
         TabIndex        =   5
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   360
         Left            =   7890
         TabIndex        =   4
         Top             =   180
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2280
         TabIndex        =   0
         Top             =   270
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         alignment       =   2
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   14936298
         disableforecolor=   0
         inputstyle      =   1
         maxvalue        =   0
         maxlength       =   4
         scrollbars      =   0
         tabonenter      =   0   'False
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS503s.frx":0000
      End
      Begin VB.Label lblType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1605
         TabIndex        =   11
         Top             =   720
         Width           =   555
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   855
         TabIndex        =   10
         Top             =   300
         Width           =   1305
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3405
      Left            =   60
      TabIndex        =   6
      Top             =   1260
      Width           =   9075
      _ExtentX        =   16007
      _ExtentY        =   6006
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   1
      Column(1)       =   "frmEMSS503s.frx":002C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS503s.frx":00F4
      FormatStyle(2)  =   "frmEMSS503s.frx":0250
      FormatStyle(3)  =   "frmEMSS503s.frx":0300
      FormatStyle(4)  =   "frmEMSS503s.frx":03B4
      FormatStyle(5)  =   "frmEMSS503s.frx":048C
      FormatStyle(6)  =   "frmEMSS503s.frx":0544
      ImageCount      =   0
      PrinterProperties=   "frmEMSS503s.frx":0624
   End
End
Attribute VB_Name = "frmEMSS503s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmEMSS503s"
Private Const SCREEN_ID = "EMSS503s"
Private Const TITLE_NAME As String = "ค้นหาอนุมัติเครื่องจักรกลซ่อมปรับปรุง"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private ID As String
Private Year As String
Private Num As String
Private TypeYear As String
Private Flag As Boolean

Private Const CONST_COL_COUNT = 7

Private Enum COL
   BUDGET_YEAR = 0
   FLAG_APPR_YEARLY
   CREATE_USER
   CREATE_DATETIME
   PLAN_APPR_ID
   ORDER_NO
   HDN_FLAG_YEARLY
End Enum

Public Property Get PlanApprID() As String
   PlanApprID = ID
End Property

Public Property Get BudgetYear() As String
   BudgetYear = Year
End Property

Public Property Get Period() As String
   Period = Num
End Property

Public Property Get FlagApprYear() As String
   FlagApprYear = TypeYear
End Property

Public Property Get FlagCheck() As Boolean
   FlagCheck = Flag
End Property

'==================================== SUB PROGRAM ==============================

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   
   m_TotalWidth = 12
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 400)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   Dim Year As String
   Dim FlagYear As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_PLAN_APPR_ID As String
   Dim out_BUDGET_YEAR As String
   Dim out_FLAG_APPR_YEARLY As String
   Dim out_PERIOD As String
   Dim out_CREATE_USER As String
   Dim out_CREATE_DATETIME As String

   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_PLAN_APPR_ID As Long
   Dim lng_BUDGET_YEAR As Long
   Dim lng_FLAG_APPR_YEARLY As Long
   Dim lng_PERIOD As Long
   Dim lng_CREATE_USER As Long
   Dim lng_CREATE_DATETIME As Long
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   Year = Trim$(txtYear.Text)
   
   If optY.value = True Then
      FlagYear = FLAG_Y
   ElseIf optN.value = True Then
      FlagYear = FLAG_N
   Else
      FlagYear = ""
   End If

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", Year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "FLAG_APPR_YEARLY", FlagYear) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSASc, "E5_LstPlanRepairAppr", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   out_PLAN_APPR_ID = SASDGetValue(gSASc, rcode, "PLAN_APPR_ID")
   out_BUDGET_YEAR = SASDGetValue(gSASc, rcode, "BUDGET_YEAR")
   out_FLAG_APPR_YEARLY = SASDGetValue(gSASc, rcode, "FLAG_APPR_YEARLY")
   out_PERIOD = SASDGetValue(gSASc, rcode, "PERIOD")
   out_CREATE_USER = SASDGetValue(gSASc, rcode, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
   Rowcount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))

   lng_PLAN_APPR_ID = 1
   lng_BUDGET_YEAR = 1
   lng_FLAG_APPR_YEARLY = 1
   lng_PERIOD = 1
   lng_CREATE_USER = 1
   lng_CREATE_DATETIME = 1

   For i = 0 To Rowcount - 1
      pData(COL.BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(COL.FLAG_APPR_YEARLY) = Trim$(GetParam(out_FLAG_APPR_YEARLY, lng_FLAG_APPR_YEARLY, blnEOF))
      pData(COL.CREATE_USER) = Trim$(GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF))
      pData(COL.CREATE_DATETIME) = modDate.ThaiDate(Trim$(GetParam(out_CREATE_DATETIME, lng_CREATE_DATETIME, blnEOF)))
      pData(COL.PLAN_APPR_ID) = Trim$(GetParam(out_PLAN_APPR_ID, lng_PLAN_APPR_ID, blnEOF))
      pData(COL.ORDER_NO) = Trim$(GetParam(out_PERIOD, lng_PERIOD, blnEOF))
      
      If pData(COL.FLAG_APPR_YEARLY) = FLAG_Y Then
         pData(COL.FLAG_APPR_YEARLY) = FLAG_Y_NAME
         pData(COL.HDN_FLAG_YEARLY) = FLAG_Y_NAME
      ElseIf pData(COL.FLAG_APPR_YEARLY) = FLAG_N Then
         pData(COL.FLAG_APPR_YEARLY) = FLAG_N_NAME & " ครั้งที่ " & pData(COL.ORDER_NO)
         pData(COL.HDN_FLAG_YEARLY) = FLAG_N_NAME
      End If
      
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
      
   optY.value = True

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
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS503s = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         ID = mCArray(grdData.row, COL.PLAN_APPR_ID)
         Year = mCArray(grdData.row, COL.BUDGET_YEAR)
         Num = mCArray(grdData.row, COL.ORDER_NO)
         'TypeYear = mCArray(grdData.row, COL.FLAG_APPR_YEARLY)
         TypeYear = mCArray(grdData.row, COL.HDN_FLAG_YEARLY)
         Flag = True
      End If
   End If

   Unload Me
   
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

'======================================= BUTTON ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   txtYear.Text = ""
   optY.value = True
   optN.value = False
   optA.value = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOk_Click()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         ID = mCArray(grdData.row, COL.PLAN_APPR_ID)
         Year = mCArray(grdData.row, COL.BUDGET_YEAR)
         Num = mCArray(grdData.row, COL.ORDER_NO)
         'TypeYear = mCArray(grdData.row, COL.FLAG_APPR_YEARLY)
         TypeYear = mCArray(grdData.row, COL.HDN_FLAG_YEARLY)
         Flag = True
      End If
   End If

   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOk_Click")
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
   If Not LoadData Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
