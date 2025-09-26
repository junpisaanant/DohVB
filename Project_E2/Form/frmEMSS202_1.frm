VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS202_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7185
   ClientLeft      =   105
   ClientTop       =   2925
   ClientWidth     =   10590
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7185
   ScaleWidth      =   10590
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9270
      TabIndex        =   2
      Top             =   6720
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   1
      Top             =   6720
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   960
      Left            =   80
      TabIndex        =   3
      Top             =   0
      Width           =   10425
      Begin EMS.SmartTextBox txtRentDocNo 
         Height          =   315
         Left            =   2040
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   375
         Width           =   2805
         _ExtentX        =   4948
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
      Begin EMS.SmartTextBox txtDate 
         Height          =   315
         Left            =   6000
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   375
         Width           =   1140
         _ExtentX        =   2011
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
      Begin VB.Label lblRentDocDate 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลงวันที่"
         Height          =   255
         Left            =   5400
         TabIndex        =   6
         Top             =   400
         Width           =   735
      End
      Begin VB.Label lblRentDocNo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขที่สัญญาเช่า"
         Height          =   255
         Left            =   840
         TabIndex        =   5
         Top             =   400
         Width           =   1095
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5580
      Left            =   75
      TabIndex        =   0
      Top             =   1020
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   9843
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS202_1.frx":0000
      FormatStyle(2)  =   "frmEMSS202_1.frx":015C
      FormatStyle(3)  =   "frmEMSS202_1.frx":020C
      FormatStyle(4)  =   "frmEMSS202_1.frx":02C0
      FormatStyle(5)  =   "frmEMSS202_1.frx":0398
      FormatStyle(6)  =   "frmEMSS202_1.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS202_1.frx":0530
   End
End
Attribute VB_Name = "frmEMSS202_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS202_1"
Private Const SCREEN_ID = "EMSS202_1"
Private Const TITLE_NAME = "ค้นหาหมายรหัสกรมในสัญญาเช่า"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String

Private Const Check_True As String = 1
Private Const Check_False As String = 0

Private Const CONST_COL_COUNT = 8
Private Const CONST_DOH_NO = 0 'หมายเลขรหัสเครื่องจักรกล
Private Const CONST_EFF_DATE = 1 'วันที่เริ่มเช่า
Private Const CONST_END_DATE = 2 'ต้องการเช่าถึง
Private Const CONST_RENT_TIME = 3 'ระยะเวลาเช่า
Private Const CONST_SIGN_RENTER_NAME = 4 'ผู้เช่า
Private Const CONST_DOH_ID = 5
Private Const CONST_RENT_DOC_DATE = 6
Private Const CONST_RENT_TYPE_CODE = 7
'Private Const CONST_END_DATE = 6


Private Const CONST_SER_COL_COUNT = 9
Private Const CONST_SER_DOC_NO = 0
Private Const CONST_SER_FLAG_APPR = 1
Private Const CONST_SER_DOH_ID = 2
Private Const CONST_SER_DOH_NO = 3
Private Const CONST_SER_CON_EFF_DATE = 4
Private Const CONST_SER_CON_EXP_DATE = 5
Private Const CONST_SER_CON_END_DATE = 6
Private Const CONST_SER_CON_RENTER_CODE = 7
Private Const CONST_SER_CON_RENTER_NAME = 8

Private m_Cancel As Boolean
Private mDOH_NO As String
Private mDOH_ID As String
Private mEFF_DATE As String
Private mEXP_DATE As String
Private mEND_DATE As String
Private mRENT_ID As String
Private mRENT_DATE As String

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property
Public Property Get gDOH_NO() As String
   gDOH_NO = mDOH_NO
End Property
Public Property Get gDOH_ID() As String
   gDOH_ID = mDOH_ID
End Property
Public Property Get gEFF_DATE() As String
   gEFF_DATE = mEFF_DATE
End Property
Public Property Get gEXP_DATE() As String
   gEXP_DATE = mEXP_DATE
End Property
Public Property Get gEND_DATE() As String
   gEND_DATE = mEND_DATE
End Property
Public Property Let RENT_ID(pData As String)
   mRENT_ID = pData
End Property
Public Property Let RENT_DATE(pData As String)
   mRENT_DATE = pData
End Property
Public Property Let DOH_NO(pData As String)
   mDOH_NO = pData
End Property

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


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call InitGrid
   m_Cancel = True
   cmdChoose.Enabled = False
   BUDGET_EQUIP_TYPE = gSelectBudget
   Call CenterForm(Me)
   
   Call LoadData
   
   txtRentDocNo.Text = mDOH_NO
   
   If GridEX1.ItemCount > 0 Then
      cmdChoose.Enabled = True
   End If
   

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
   Next
   
   mArray.Clear
   mGridEX.Rebind
   cmdChoose.Enabled = False
   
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
   Set frmEMSS202_1 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



Private Sub GridEX1_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEX1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_KeyDown")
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

Call Grid_Init_Default(GridEX1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสเครื่องจักรกล", 3, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มเช่า", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ต้องการเช่าถึง", 2, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ระยะเวลาเช่า", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เช่า", 3, jgexAlignLeft)
m_TotalWidth = 13
   
Call CrateGrid(GridEX1, m_GXColumns, m_TotalWidth)

Call mArray.init(CONST_COL_COUNT)
Call mGridEX.InitObject(GridEX1, mArray, , False)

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
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long
Dim sEQ_TYPE_CODE As String: Dim sEQ_MAKE_CODE As String
Dim sEQ_CAP_CODE As String: Dim sEQ_NUM As String
Dim sEQ_YY As String: Dim sLICENSE_NUM As String
Dim sLICENSE_NUM_LIKE As String
Dim cls As clsPipeData

Dim dConEffDate As Date
Dim dConEndDate As Date
Dim pDocNo As String
Dim pFlagAppr As String
Dim pDohID As String
Dim pDohNo As String
Dim pConEffDate As String
Dim pConExpDate As String
Dim pConEndDate As String
Dim pRenterCode As String
Dim pRenterName As String: Dim rentTime As String:    Dim pRentDocDate  As String: Dim pRentTypeCode As String
Dim months As Long: Dim weeks As Long: Dim days As Long: Dim hours As Long
Dim tmp  As String
Dim i As Long

   LoadData = False

   mArray.Clear
   pSASD = gSASc.SASDAlloc

   'input Data
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENT_ID", mRENT_ID) Then GoTo BEFORE_EXIT
   
   ' Call Service
   If Not CallService(gSASc, "E2_LstRentEquipNum", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   lngRowCount = SASDGetValue(gSASc, rcode, row_count)
   lngColCount = SASDGetValue(gSASc, rcode, COL_COUNT)


   Set cls = New clsPipeData
   If Not cls.init(gSASc, RowPipe, lngRowCount, CONST_SER_COL_COUNT, rcode) Then GoTo BEFORE_EXIT
   

   If lngRowCount < 1 Then GoTo BEFORE_EXIT
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To lngRowCount - 1
   
      Call cls.SetValue(i, "RECORD")
      months = 0
      weeks = 0
      days = 0
      hours = 0
      pDocNo = cls.GetValue(i)
      pFlagAppr = cls.GetValue(i)
      pDohID = cls.GetValue(i)
      pDohNo = cls.GetValue(i)
      pConEffDate = cls.GetValue(i)
      pConExpDate = cls.GetValue(i)
      pConEndDate = cls.GetValue(i)
      pRenterCode = cls.GetValue(i)
      pRenterName = cls.GetValue(i)
      pRentDocDate = cls.GetValue(i)
      rentTime = cls.GetValue(i)
      pRentTypeCode = cls.GetValue(i)
      
      
      pData(CONST_DOH_NO) = Format_Machine(pDohNo)
      pData(CONST_EFF_DATE) = UserDateToThai(pConEffDate)
      pData(CONST_END_DATE) = UserDateToThai(pConEndDate)
      pData(CONST_SIGN_RENTER_NAME) = pRenterName
      pData(CONST_DOH_ID) = pDohID

         
      If pRentTypeCode = "H" Then
         hours = val(rentTime)
         rentTime = hours
      Else
         If Len(pConEffDate) > 0 And Len(pConEndDate) > 0 Then
            dConEffDate = Str2Date(pConEffDate)
            dConEndDate = Str2Date(pConEndDate)
            Select Case pRentTypeCode
               Case "M", "A"
                  'rentTime = GetMonthsInBetween(dConEffDate, dConEndDate + 1, months, days)
                  rentTime = GetMonthsInBetweenFromCalRent(modDate.DateToYMD(dConEffDate), modDate.DateToYMD(dConEndDate), months, days)
               Case "W"
                  rentTime = GetWeeksInBetween(dConEffDate, dConEndDate + 1, weeks, days)
               Case "D"
                  days = GetDaysInBetween(dConEffDate, dConEndDate + 1)
                  rentTime = days
            End Select
         End If
      End If
      tmp = ""
      If pRentTypeCode <> "H" Then
         If months > 0 Then tmp = tmp & months & " เดือน "
         If weeks > 0 Then tmp = tmp & weeks & " สัปดาห์ "
         If days > 0 Then tmp = tmp & days & " วัน "
      Else
         If hours > 0 Then tmp = tmp & hours & " ชั่วโมง "
      End If
      
      pData(CONST_RENT_TIME) = tmp
      
      
      mArray.Add pData
   Next i

   mGridEX.Rebind
   LoadData = True
   txtDate.Text = ThaiDate(pRentDocDate)
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mArray.ItemCount <> 0 Then
      mDOH_NO = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_DOH_NO)
      mDOH_ID = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_DOH_ID)
      mEFF_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_EFF_DATE)
      mEND_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_END_DATE)
      'mEND_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_END_DATE)
      'mEND_DATE = mArray.data(GridEX1.RowIndex(GridEX1.row), CONST_CON_END_DATE)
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


