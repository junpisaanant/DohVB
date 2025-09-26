VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS249 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลใบแจ้งหนี้/เพิ่มหนี้ [ACCS249]"
   ClientHeight    =   5940
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9870
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   9870
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5925
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9900
      Begin VB.Frame frmCondition 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1200
         Left            =   90
         TabIndex        =   4
         Top             =   120
         Width           =   9720
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8040
            TabIndex        =   10
            Top             =   200
            Width           =   1335
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8040
            TabIndex        =   9
            Top             =   640
            Width           =   1335
         End
         Begin VB.ComboBox cboRentMonth 
            Height          =   315
            Left            =   3075
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   600
            Width           =   1485
         End
         Begin EMS.SmartTextBox txtRentYear 
            Height          =   315
            Left            =   5355
            TabIndex        =   6
            Top             =   600
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   2575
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
         Begin EMS.SmartTextBox txtBudgetYear 
            Height          =   315
            Left            =   3075
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
            MaxValue        =   2575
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
         Begin VB.Label lblBudgetYear 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1245
            TabIndex        =   12
            Top             =   300
            Width           =   1740
         End
         Begin VB.Label lblRentMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ค่าเช่าประจำเดือน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1725
            TabIndex        =   8
            Top             =   660
            Width           =   1260
         End
         Begin VB.Label lblRentYear 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ปี พ.ศ."
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4800
            TabIndex        =   7
            Top             =   660
            Width           =   480
         End
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8475
         TabIndex        =   2
         Top             =   5430
         Width           =   1335
      End
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   90
         TabIndex        =   1
         Top             =   5430
         Width           =   1335
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3900
         Left            =   90
         TabIndex        =   3
         Top             =   1395
         Width           =   9720
         _ExtentX        =   17145
         _ExtentY        =   6879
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
         FormatStyle(1)  =   "frmACCS249.frx":0000
         FormatStyle(2)  =   "frmACCS249.frx":015C
         FormatStyle(3)  =   "frmACCS249.frx":020C
         FormatStyle(4)  =   "frmACCS249.frx":02C0
         FormatStyle(5)  =   "frmACCS249.frx":0398
         FormatStyle(6)  =   "frmACCS249.frx":0450
         FormatStyle(7)  =   "frmACCS249.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS249.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS249"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS249"
Private Const SCREEN_ID = "ACCS249"
Private Const TITLE_NAME = "ข้อมูลใบแจ้งหนี้/เพิ่มหนี้"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mLock As ClsLockUI

Private mOrgID As String
Private mBudgetYear As String
Private mMappingType As String

Private m_CANCEL As Boolean
Private mDccID As String
Private mInvID As String
Private mTypeDocNO As String
Private mTypeDocDate As String
Private mDocNO As String
Private mDocDate As String
Private mInvoiceAmt As String
Private mRemainAmt As String
Private mOutputOption As String
Private mRenterName As String
Private mRenterID As String
Private mPayAmt As String
Private mCreditAmt As String
Private mOrgTask As String
Private mCreateInvOrgName As String
Private mRecoupAmt As String
Private mInvWAmt As String
Private mInvCAmt As String
Private mInvVAmt As String
Private mInvOAmt As String
Private mInvSAmt As String
Private mInvVatAmt As String

Private mRemainW As String
Private mRemainC As String
Private mRemainV As String
Private mRemainO As String
Private mRemainS As String
Private mRemainVAT As String
Private mRentMonthYear As String
Private mInvBudgetYear As String
Private mRentYYYYMM As String

Private Enum COL
   C_INV_BUDGET_YEAR
   C_RENT_MONTH_NAME
   C_TYPE_DOC_DATE
   C_TYPE_DOC_NO
   C_DOC_NO
   C_DOC_DATE
   C_INVOICE_AMT
   C_REMAIN_AMT
   C_PAY_AMT
   C_CREDIT_AMT
   C_INV_ID
   C_DCC_ID
   C_RENTER_NAME
   C_RENTER_ID
   C_ORG_TASK
   CREATE_INV_ORG_NAME
   C_RECOUP_AMT
   C_INV_W_AMT
   C_INV_C_AMT
   C_INV_V_AMT
   C_INV_O_AMT
   C_INV_S_AMT
   C_INV_VAT_AMT
   C_REMAIN_W
   C_REMAIN_C
   C_REMAIN_V
   C_REMAIN_O
   C_REMAIN_S
   C_REMAIN_VAT
   C_RENT_YYYY_MM
   C_COUNT
End Enum

Public Property Let P_ORG_ID(pValue As String)
   mOrgID = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Public Property Let P_OUTPUT_OPTION(pValue As String)
   mOutputOption = pValue
End Property

Public Property Let P_MAPPING_TYPE(pValue As String)
   mMappingType = pValue
End Property

Public Property Let P_CREATE_INV_ORG_NAME(pValue As String)
   mCreateInvOrgName = pValue
End Property


'************* OUTPUT *************
Public Property Get P_SELECT_CANCEL() As Boolean
   P_SELECT_CANCEL = m_CANCEL
End Property

Public Property Get P_ORG_TASK() As String
   P_ORG_TASK = mOrgTask
End Property

Public Property Get P_INV_ID() As String
   P_INV_ID = mInvID
End Property

Public Property Get P_DCC_ID() As String
   P_DCC_ID = mDccID
End Property

Public Property Get P_TYPE_DOC_NO() As String
   P_TYPE_DOC_NO = mTypeDocNO
End Property

Public Property Get P_TYPE_DOC_DATE() As String
   P_TYPE_DOC_DATE = mTypeDocDate
End Property

Public Property Get P_DOC_NO() As String
   P_DOC_NO = mDocNO
End Property

Public Property Get P_DOC_DATE() As String
   P_DOC_DATE = mDocDate
End Property

Public Property Get P_INVOICE_AMT() As String
   P_INVOICE_AMT = mInvoiceAmt
End Property

Public Property Get P_REMAIN_AMT() As String
   P_REMAIN_AMT = mRemainAmt
End Property

Public Property Get P_RECOUP_AMT() As String
   P_RECOUP_AMT = mRecoupAmt
End Property

Public Property Get P_RENTER_ID() As String
   P_RENTER_ID = mRenterID
End Property

Public Property Get P_RENTER_NAME() As String
   P_RENTER_NAME = mRenterName
End Property

Public Property Get P_PAY_AMT() As String
   P_PAY_AMT = mPayAmt
End Property

Public Property Get P_CREDIT_AMT() As String
   P_CREDIT_AMT = mCreditAmt
End Property

Public Property Get P_INV_W_AMT() As String
   P_INV_W_AMT = mInvWAmt
End Property

Public Property Get P_INV_C_AMT() As String
   P_INV_C_AMT = mInvCAmt
End Property

Public Property Get P_INV_V_AMT() As String
   P_INV_V_AMT = mInvVAmt
End Property

Public Property Get P_INV_O_AMT() As String
   P_INV_O_AMT = mInvOAmt
End Property

Public Property Get P_INV_S_AMT() As String
   P_INV_S_AMT = mInvSAmt
End Property

Public Property Get P_INV_VAT_AMT() As String
   P_INV_VAT_AMT = mInvVatAmt
End Property

Public Property Get P_REMAIN_W() As String
   P_REMAIN_W = mRemainW
End Property

Public Property Get P_REMAIN_C() As String
   P_REMAIN_C = mRemainC
End Property

Public Property Get P_REMAIN_V() As String
   P_REMAIN_V = mRemainV
End Property

Public Property Get P_REMAIN_O() As String
   P_REMAIN_O = mRemainO
End Property

Public Property Get P_REMAIN_S() As String
   P_REMAIN_S = mRemainS
End Property

Public Property Get P_REMAIN_VAT() As String
   P_REMAIN_VAT = mRemainVAT
End Property

Public Property Get P_CREATE_INV_ORG_NAME() As String
   P_CREATE_INV_ORG_NAME = mCreateInvOrgName
End Property

Public Property Get P_RENT_MONTH_YEAR() As String
   P_RENT_MONTH_YEAR = mRentMonthYear
End Property

Public Property Get P_INV_BUDGET_YEAR() As String
   P_INV_BUDGET_YEAR = mInvBudgetYear
End Property

Public Property Get P_RENT_YYYY_MM() As String
   P_RENT_YYYY_MM = mRentYYYYMM
End Property

'================================= Sub Program =================================

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
    Index = 0
    cboRentMonth.TabIndex = Index
    Index = Index + 1
    txtRentYear.TabIndex = Index
    Index = Index + 1
    cmdSearch.TabIndex = Index
    Index = Index + 1
    cmdClear.TabIndex = Index
    Index = Index + 1
    grdData.TabIndex = Index
    Index = Index + 1
    cmdSelect.TabIndex = Index
    Index = Index + 1
    cmdExit.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub initData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"

    cboRentMonth.Clear
   Call LoadComboMonth(cboRentMonth)
   Call cboRentMonth.AddItem("", 0)
    
    txtBudgetYear.Text = mBudgetYear
    
   m_CANCEL = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าประจำปีงบประมาณ", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเช่าเดือน / ปี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แจ้งหนี้", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบแจ้งหนี้/เพิ่มหนี้", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่หนังสือ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่แจ้งหนี้", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ค้างชำระ", 3, jgexAlignRight)
      
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.Init(COL.C_COUNT)
      
   Call mCGridEx.InitObject(grdData, mCArray, , False)


   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
   On Error GoTo ErrHandle
   
      cboRentMonth.listindex = 0
      txtRentYear.Text = ""
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
   On Error GoTo ErrHandle

      If grdData.RowCount > 0 Then
        mCArray.Clear
        mCGridEx.Rebind
      End If
   
    cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle

   ValidateData = False
   
   Dim eERR As Enum_ErrorType
   Dim cls As clsRenter
   Set cls = New clsRenter
        
   '====== ค่าเช่าประจำเดือน / ปี
   If (Trim(txtRentYear.Text) <> "" And cboRentMonth.Text = "") Then
         MsgBox GetMsg(Missing_Data, "ค่าเช่าเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If cboRentMonth.Visible And cboRentMonth.Enabled Then
            cboRentMonth.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
    
   If (Trim(txtRentYear.Text) = "" And cboRentMonth.Text <> "") Then
         MsgBox GetMsg(Missing_Data, "ปี พ.ศ."), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtRentYear.Visible And txtRentYear.Enabled Then
            txtRentYear.SetFocus
         End If
         GoTo BEFORE_EXIT
   End If
  
   ValidateData = True
   
BEFORE_EXIT:
   Set cls = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim pdata(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   Dim strYearMonth As String
   Dim mm As String
      
   LoadData = False

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   '====== ค่าเช่าประจำเดือน / ปี
   mm = ""
   strYearMonth = ""
   If cboRentMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboRentMonth, mm)
      mm = Format$(val(mm), "00")
      If txtRentYear.Text = "" Then
         MsgBox GetMsg(Missing_Data, "ปี พ.ศ."), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtRentYear.Visible And txtRentYear.Enabled Then
            txtRentYear.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If

      strYearMonth = Trim(txtRentYear.Text) & mm
   End If
     
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", mBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_YYYY_MM", strYearMonth) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OUTPUT_OPTION", mOutputOption) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAPPING_TYPE", mMappingType) Then GoTo BEFORE_EXIT
                  
   If Not modUtil.CallService(gSaSc, "A2_LstInvoiceForMap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))
   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
   Call cls.SetValue(COL.C_RENT_MONTH_NAME, "RENT_MONTH_NAME")
   Call cls.SetValue(COL.C_TYPE_DOC_DATE, "TYPE_DOC_DATE")
   Call cls.SetValue(COL.C_TYPE_DOC_NO, "TYPE_DOC_NO")
   Call cls.SetValue(COL.C_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.C_DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.C_INVOICE_AMT, "INVOICE_AMT")
   Call cls.SetValue(COL.C_REMAIN_AMT, "REMAIN_AMT")
   Call cls.SetValue(COL.C_INV_ID, "INV_ID")
   Call cls.SetValue(COL.C_DCC_ID, "DCC_ID")
   Call cls.SetValue(COL.C_RENTER_NAME, "RENTER_NAME")
   Call cls.SetValue(COL.C_RENTER_ID, "RENTER_ID")
   Call cls.SetValue(COL.C_PAY_AMT, "PAY_AMT")
   Call cls.SetValue(COL.C_CREDIT_AMT, "CREDIT_AMT")
   Call cls.SetValue(COL.C_ORG_TASK, "ORG_TASK")
   Call cls.SetValue(COL.CREATE_INV_ORG_NAME, "CREATE_INV_ORG_NAME")
   Call cls.SetValue(COL.C_RECOUP_AMT, "RECOUP_AMT")
   Call cls.SetValue(COL.C_INV_W_AMT, "INV_W_AMT")
   Call cls.SetValue(COL.C_INV_C_AMT, "INV_C_AMT")
   Call cls.SetValue(COL.C_INV_V_AMT, "INV_V_AMT")
   Call cls.SetValue(COL.C_INV_O_AMT, "INV_O_AMT")
   Call cls.SetValue(COL.C_INV_S_AMT, "INV_S_AMT")
   Call cls.SetValue(COL.C_INV_VAT_AMT, "INV_VAT_AMT")
   Call cls.SetValue(COL.C_REMAIN_W, "REMAIN_W_AMT")
   Call cls.SetValue(COL.C_REMAIN_C, "REMAIN_C_AMT")
   Call cls.SetValue(COL.C_REMAIN_V, "REMAIN_V_AMT")
   Call cls.SetValue(COL.C_REMAIN_O, "REMAIN_O_AMT")
   Call cls.SetValue(COL.C_REMAIN_S, "REMAIN_S_AMT")
   Call cls.SetValue(COL.C_REMAIN_VAT, "REMAIN_VAT_AMT")
   Call cls.SetValue(COL.C_INV_BUDGET_YEAR, "INV_BUDGET_YEAR")
   Call cls.SetValue(COL.C_RENT_YYYY_MM, "RENT_YYYY_MM")
   
   For i = 0 To RowCount - 1
      pdata(COL.C_RENT_MONTH_NAME) = cls.GetValue(COL.C_RENT_MONTH_NAME)
      pdata(COL.C_TYPE_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_TYPE_DOC_DATE))
      pdata(COL.C_TYPE_DOC_NO) = cls.GetValue(COL.C_TYPE_DOC_NO)
      pdata(COL.C_DOC_NO) = cls.GetValue(COL.C_DOC_NO)
      pdata(COL.C_DOC_DATE) = ThaiDate(cls.GetValue(COL.C_DOC_DATE))
      pdata(COL.C_INVOICE_AMT) = Format_Money(cls.GetValue(COL.C_INVOICE_AMT))
      pdata(COL.C_REMAIN_AMT) = Format_Money(cls.GetValue(COL.C_REMAIN_AMT))
      pdata(COL.C_PAY_AMT) = Format_Money(cls.GetValue(COL.C_PAY_AMT))
      pdata(COL.C_CREDIT_AMT) = Format_Money(cls.GetValue(COL.C_CREDIT_AMT))
      pdata(COL.C_INV_ID) = cls.GetValue(COL.C_INV_ID)
      pdata(COL.C_DCC_ID) = cls.GetValue(COL.C_DCC_ID)
      pdata(COL.C_RENTER_ID) = cls.GetValue(COL.C_RENTER_ID)
      pdata(COL.C_RENTER_NAME) = cls.GetValue(COL.C_RENTER_NAME)
      pdata(COL.C_ORG_TASK) = cls.GetValue(COL.C_ORG_TASK)
      pdata(COL.CREATE_INV_ORG_NAME) = cls.GetValue(COL.CREATE_INV_ORG_NAME)
      pdata(COL.C_RECOUP_AMT) = Format_Money(cls.GetValue(COL.C_RECOUP_AMT))
      pdata(COL.C_INV_W_AMT) = Format_Money(cls.GetValue(COL.C_INV_W_AMT))
      pdata(COL.C_INV_C_AMT) = Format_Money(cls.GetValue(COL.C_INV_C_AMT))
      pdata(COL.C_INV_V_AMT) = Format_Money(cls.GetValue(COL.C_INV_V_AMT))
      pdata(COL.C_INV_O_AMT) = Format_Money(cls.GetValue(COL.C_INV_O_AMT))
      pdata(COL.C_INV_S_AMT) = Format_Money(cls.GetValue(COL.C_INV_S_AMT))
      pdata(COL.C_INV_VAT_AMT) = Format_Money(cls.GetValue(COL.C_INV_VAT_AMT))
      pdata(COL.C_REMAIN_W) = Format_Money(cls.GetValue(COL.C_REMAIN_W))
      pdata(COL.C_REMAIN_C) = Format_Money(cls.GetValue(COL.C_REMAIN_C))
      pdata(COL.C_REMAIN_V) = Format_Money(cls.GetValue(COL.C_REMAIN_V))
      pdata(COL.C_REMAIN_O) = Format_Money(cls.GetValue(COL.C_REMAIN_O))
      pdata(COL.C_REMAIN_S) = Format_Money(cls.GetValue(COL.C_REMAIN_S))
      pdata(COL.C_REMAIN_VAT) = Format_Money(cls.GetValue(COL.C_REMAIN_VAT))
      pdata(COL.C_INV_BUDGET_YEAR) = cls.GetValue(COL.C_INV_BUDGET_YEAR)
      pdata(COL.C_RENT_YYYY_MM) = cls.GetValue(COL.C_RENT_YYYY_MM)
      mCArray.Add pdata
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mDccID = mCArray(grdData.row, COL.C_DCC_ID)
   mInvID = mCArray(grdData.row, COL.C_INV_ID)
   mTypeDocNO = mCArray(grdData.row, COL.C_TYPE_DOC_NO)
   mTypeDocDate = mCArray(grdData.row, COL.C_TYPE_DOC_DATE)
   mDocNO = mCArray(grdData.row, COL.C_DOC_NO)
   mDocDate = mCArray(grdData.row, COL.C_DOC_DATE)
   mInvoiceAmt = mCArray(grdData.row, COL.C_INVOICE_AMT)
   mRemainAmt = mCArray(grdData.row, COL.C_REMAIN_AMT)
   mRenterID = mCArray(grdData.row, COL.C_RENTER_ID)
   mRenterName = mCArray(grdData.row, COL.C_RENTER_NAME)
   mPayAmt = mCArray(grdData.row, COL.C_PAY_AMT)
   mCreditAmt = mCArray(grdData.row, COL.C_CREDIT_AMT)
   mOrgTask = mCArray(grdData.row, COL.C_ORG_TASK)
   mCreateInvOrgName = mCArray(grdData.row, COL.CREATE_INV_ORG_NAME)
   mRecoupAmt = mCArray(grdData.row, COL.C_RECOUP_AMT)
   mInvWAmt = mCArray(grdData.row, COL.C_INV_W_AMT)
   mInvCAmt = mCArray(grdData.row, COL.C_INV_C_AMT)
   mInvVAmt = mCArray(grdData.row, COL.C_INV_V_AMT)
   mInvOAmt = mCArray(grdData.row, COL.C_INV_O_AMT)
   mInvSAmt = mCArray(grdData.row, COL.C_INV_S_AMT)
   mInvVatAmt = mCArray(grdData.row, COL.C_INV_VAT_AMT)
   mRemainW = mCArray(grdData.row, COL.C_REMAIN_W)
   mRemainC = mCArray(grdData.row, COL.C_REMAIN_C)
   mRemainV = mCArray(grdData.row, COL.C_REMAIN_V)
   mRemainO = mCArray(grdData.row, COL.C_REMAIN_O)
   mRemainS = mCArray(grdData.row, COL.C_REMAIN_S)
   mRemainVAT = mCArray(grdData.row, COL.C_REMAIN_VAT)
   mRentMonthYear = mCArray(grdData.row, COL.C_RENT_MONTH_NAME)
   mInvBudgetYear = mCArray(grdData.row, COL.C_INV_BUDGET_YEAR)
   mRentYYYYMM = mCArray(grdData.row, COL.C_RENT_YYYY_MM)
   
   m_CANCEL = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboRentMonth_Click()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRentMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      mLock.UnlockUI
      If cboRentMonth.Visible And cboRentMonth.Enabled Then
         cboRentMonth.SetFocus
      End If
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   cmdSelect.Enabled = True
     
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
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'==================================== Event ====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
   Call SetTabIndex
   Call initData

   Call CenterForm(Me)
   
   cmdSelect.Enabled = False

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

'==================================== Button ====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   m_CANCEL = True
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

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRentYear_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

