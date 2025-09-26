VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS145 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6810
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9810
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6810
   ScaleWidth      =   9810
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8520
      TabIndex        =   6
      Top             =   6360
      Width           =   1230
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   6360
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1125
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   9795
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   1365
         TabIndex        =   0
         Top             =   270
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8160
         TabIndex        =   4
         Top             =   600
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8175
         TabIndex        =   3
         Top             =   240
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtFirstName 
         Height          =   315
         Left            =   1365
         TabIndex        =   1
         Top             =   675
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtLastName 
         Height          =   315
         Left            =   4260
         TabIndex        =   2
         Top             =   660
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblFirstName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1080
         TabIndex        =   10
         Top             =   675
         Width           =   195
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   420
         TabIndex        =   9
         Top             =   285
         Width           =   870
      End
      Begin VB.Label lblLastName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "นามสกุล"
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   3600
         TabIndex        =   8
         Top             =   660
         Width           =   585
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5025
      Left            =   0
      TabIndex        =   11
      Top             =   1200
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   8864
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS145.frx":0000
      FormatStyle(2)  =   "frmEMSS145.frx":015C
      FormatStyle(3)  =   "frmEMSS145.frx":020C
      FormatStyle(4)  =   "frmEMSS145.frx":02C0
      FormatStyle(5)  =   "frmEMSS145.frx":0398
      FormatStyle(6)  =   "frmEMSS145.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS145.frx":0530
   End
End
Attribute VB_Name = "frmEMSS145"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS145"
Private Const SCREEN_ID = "EMSS145"
Private Const TITLE_NAME = "ค้นหาคณะกรรมการตรวจสอบพัสดุคงคลังประจำปี"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private CommitteeID As String
Private mBudgetYear As String

Private Const CONST_COL_COUNT = 9

Private Enum COL
   seq = 0
   Year_Budget
   Full_Name
   Position
   Status
   
   'Hide Column
   
   ORDER_NO
   Audit_Comm_ID
   T_Name
   F_Name
   L_Name
End Enum


Public Property Get BUDGET_YEAR() As String
   BUDGET_YEAR = mBudgetYear
End Property
Public Property Get AuditCommitteeID() As String
   AuditCommitteeID = CommitteeID
End Property

'==================================== SUB PROGRAM ==============================

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If (Trim$(txtYear.Text) = "") And (Trim$(txtFirstName.Text) = "") And (Trim$(txtLastName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ-นามสกุล", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ตำแหน่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)
   
   m_TotalWidth = 15

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   Dim orgID As String
   Dim BudgetYear As String
   Dim BudgetYearFlag As String
   Dim FirstName As String
   Dim FirstNameFlag As String
   Dim LastName As String
   Dim LastNameFlag As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_ORDER_NO As String
   Dim out_Audit_Comm_ID As String
   Dim out_Budget_Year As String
   Dim out_TITLE_NAME As String
   Dim out_FIRST_NAME As String
   Dim out_LAST_NAME As String
   Dim out_POSITION As String
   Dim out_STATUS As String


   'ตัวเลขบอกลำดับข้อมูลบน pipe
   
   Dim lng_ORDER_NO As Long
   Dim lng_Audit_Comm_ID As Long
   Dim lng_Budget_Year As Long
   Dim lng_TITLE_NAME As Long
   Dim lng_FIRST_NAME As Long
   Dim lng_LAST_NAME As Long
   Dim lng_POSITION As Long
   Dim lng_STATUS As Long
   Dim blnEOF As Boolean

   LoadData = False

   Call mCArray.init(CONST_COL_COUNT)
   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   orgID = gUser.Org_ID
   BudgetYear = ReplaceStarWithPercent(Trim$(txtYear.Text), BudgetYearFlag)
   FirstName = ReplaceStarWithPercent(Trim$(txtFirstName.Text), FirstNameFlag)
   LastName = ReplaceStarWithPercent(Trim$(txtLastName.Text), LastNameFlag)
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", orgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", BudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR_FLAG", BudgetYearFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME", FirstName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME_FLAG", FirstNameFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME", LastName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME_FLAG", LastNameFlag) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstEquipAuditCommittee", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_ORDER_NO = SASDGetValue(gSaSc, rcode, "ORDER_NO")
   out_Audit_Comm_ID = SASDGetValue(gSaSc, rcode, "AUDIT_COMM_ID")
   out_Budget_Year = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_TITLE_NAME = SASDGetValue(gSaSc, rcode, "TITLE_NAME")
   out_FIRST_NAME = SASDGetValue(gSaSc, rcode, "FIRST_NAME")
   out_LAST_NAME = SASDGetValue(gSaSc, rcode, "LAST_NAME")
   out_POSITION = SASDGetValue(gSaSc, rcode, "POSITION")
   out_STATUS = SASDGetValue(gSaSc, rcode, "STATUS")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))

   lng_ORDER_NO = 1
   lng_Audit_Comm_ID = 1
   lng_Budget_Year = 1
   
   lng_TITLE_NAME = 1
   lng_FIRST_NAME = 1
   lng_LAST_NAME = 1
   lng_POSITION = 1
   lng_STATUS = 1
   
   For i = 0 To Rowcount - 1
      pData(COL.seq) = i + 1
      pData(COL.ORDER_NO) = Trim$(GetParam(out_ORDER_NO, lng_ORDER_NO, blnEOF))
      pData(COL.Audit_Comm_ID) = Trim$(GetParam(out_Audit_Comm_ID, lng_Audit_Comm_ID, blnEOF))
      pData(COL.Year_Budget) = Trim$(GetParam(out_Budget_Year, lng_Budget_Year, blnEOF))
      pData(COL.T_Name) = Trim$(GetParam(out_TITLE_NAME, lng_TITLE_NAME, blnEOF))
      pData(COL.F_Name) = Trim$(GetParam(out_FIRST_NAME, lng_FIRST_NAME, blnEOF))
      pData(COL.L_Name) = Trim$(GetParam(out_LAST_NAME, lng_LAST_NAME, blnEOF))
      pData(COL.Full_Name) = modUtil.FormatFullName(pData(COL.T_Name), pData(COL.F_Name), pData(COL.L_Name))
      pData(COL.Position) = Trim$(GetParam(out_POSITION, lng_POSITION, blnEOF))
      pData(COL.Status) = Trim$(GetParam(out_STATUS, lng_STATUS, blnEOF))
      If pData(COL.Status) = "Y" Then
         pData(COL.Status) = "ใช้งาน"
      ElseIf pData(COL.Status) = "N" Then
         pData(COL.Status) = "ยกเลิก"
      End If
      
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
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
   Set frmEMSS145 = Nothing
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectData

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

Private Function SelectData()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         CommitteeID = mCArray(grdData.row, COL.Audit_Comm_ID)
         mBudgetYear = mCArray(grdData.row, COL.Year_Budget)
      End If
   End If

   Me.Hide
   
BEFORE_EXIT:

   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Function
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

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   mCArray.Clear
   mCGridEx.Rebind
   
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not ValidateData Then GoTo BEFORE_EXIT
   Call LoadData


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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
